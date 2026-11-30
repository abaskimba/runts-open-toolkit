"""Catalogo nazionale, coda persistente e conservazione dei file originali."""
from contextlib import contextmanager
from datetime import datetime, timezone
from hashlib import sha256
from io import BytesIO
from pathlib import Path, PurePosixPath
from tempfile import NamedTemporaryFile, TemporaryDirectory
from zipfile import ZipFile, BadZipFile
import csv
import json
import os
import re
import shutil
import sqlite3
import time
import warnings

from asn1crypto import cms, pem
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.cell import WriteOnlyCell
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

from portale import Errore, Identita, Struttura, Pausa, Portale, RICERCA, pulisci
from categorie import ETICHETTE, rete_si, sezione as sezione_runts


def adesso():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def impronta(path):
    h = sha256()
    with path.open("rb") as f:
        while blocco := f.read(512 * 1024):
            h.update(blocco)
    return h.hexdigest()


def analizza(path):
    """Controlli di formato e leggibilità. La verifica delle firme è separata."""
    try:
        with path.open("rb") as f:
            testa = f.read(16)
            f.seek(0)
            formato = "PDF"
            if testa.startswith(b"%PDF-"):
                doc = PdfReader(f, strict=False)
            else:
                raw = f.read()
                if pem.detect(raw):
                    raw = pem.unarmor(raw)[2]
                info = cms.ContentInfo.load(raw, strict=True)
                if info["content_type"].native != "signed_data":
                    raise ValueError("Il contenitore non è un CMS SignedData")
                signed = info["content"]
                if len(signed["signer_infos"]) == 0:
                    raise ValueError("Manca il firmatario CMS")
                inner = signed["encap_content_info"]["content"].native
                if not isinstance(inner, bytes) or not inner.startswith(b"%PDF-"):
                    raise ValueError("Il contenuto firmato non è un PDF incorporato")
                doc = PdfReader(BytesIO(inner), strict=False)
                formato = "P7M"
            if doc.is_encrypted and not doc.decrypt(""):
                raise ValueError("PDF protetto con password")
            pagine = len(doc.pages)
            if pagine < 1:
                raise ValueError("Nessuna pagina leggibile")
        return formato, pagine, path.stat().st_size, impronta(path)
    except OSError:
        raise
    except Exception as exc:
        raise Errore(f"Allegato C02 da verificare ({str(exc)[:180]}).") from exc


@contextmanager
def blocco(root, nome="scrittura.lock"):
    root.mkdir(parents=True, exist_ok=True)
    with (root / nome).open("a+b") as lock:
        if lock.tell() == 0:
            lock.write(b"0")
            lock.flush()
        lock.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise Errore("Un'altra acquisizione sta usando questo archivio.") from exc
        yield


@contextmanager
def accesso(root):
    with blocco(root):
        db = sqlite3.connect(root / "archivio.sqlite3", timeout=10)
        db.row_factory = sqlite3.Row
        try:
            db.execute("PRAGMA foreign_keys=ON")
            db.executescript("""
                CREATE TABLE IF NOT EXISTS info(k TEXT PRIMARY KEY, v TEXT NOT NULL);
                CREATE TABLE IF NOT EXISTS elenco(
                    cf TEXT PRIMARY KEY, rep TEXT UNIQUE NOT NULL, ente TEXT, sezione TEXT,
                    provincia TEXT, comune TEXT, ordine TEXT);
                CREATE INDEX IF NOT EXISTS selezione ON elenco(sezione,provincia,ordine);
                CREATE TABLE IF NOT EXISTS storico(
                    cf TEXT PRIMARY KEY, rep TEXT NOT NULL, ente TEXT, sezione TEXT, provincia TEXT,
                    sha TEXT NOT NULL, byte INTEGER, giorno TEXT, data_agg TEXT, percorso TEXT);
                CREATE TABLE IF NOT EXISTS coda(
                    cf TEXT PRIMARY KEY, rep TEXT NOT NULL, ente TEXT, sezione TEXT,
                    provincia TEXT, comune TEXT, stato TEXT NOT NULL DEFAULT 'in_coda',
                    tentativi INTEGER NOT NULL DEFAULT 0, ultimo TEXT DEFAULT '', nota TEXT DEFAULT '',
                    numero_c02 INTEGER, data_elenco TEXT DEFAULT '');
                CREATE TABLE IF NOT EXISTS documenti(
                    cf TEXT NOT NULL REFERENCES coda(cf), sha TEXT NOT NULL, formato TEXT, byte INTEGER,
                    pagine INTEGER, percorso TEXT, fonte TEXT, scheda TEXT, download TEXT,
                    nome_fonte TEXT, data_riga TEXT, data_agg TEXT, acquisito TEXT, visto TEXT,
                    presente INTEGER, PRIMARY KEY(cf,sha));
                CREATE TABLE IF NOT EXISTS eventi(
                    id INTEGER PRIMARY KEY, quando TEXT, cf TEXT, stato TEXT, nota TEXT);
            """)
            with db:
                for tabella in ("elenco", "coda"):
                    if "rete" not in {r[1] for r in db.execute("PRAGMA table_info("+tabella+")")}:
                        db.execute("ALTER TABLE "+tabella+" ADD COLUMN rete INTEGER NOT NULL DEFAULT 0")
                for col, default in (("codice","C02"),("titolo","STATUTO")):
                    if col not in {r[1] for r in db.execute("PRAGMA table_info(documenti)")}:
                        db.execute(f"ALTER TABLE documenti ADD COLUMN {col} TEXT NOT NULL DEFAULT '{default}'")
                db.execute("CREATE INDEX IF NOT EXISTS coda_lavoro ON coda(stato,tentativi)")
            if (Path(__file__).parent / "campione.csv").is_file() and db.execute("SELECT count(*) FROM storico").fetchone()[0] == 0:
                with (Path(__file__).parent / "campione.csv").open(encoding="utf-8-sig", newline="") as f, db:
                    db.executemany("INSERT INTO storico VALUES (:cf,:rep,:ente,:sezione,:provincia,:sha,:byte,:giorno,:data_agg,:percorso)", csv.DictReader(f))
            yield db
        finally:
            db.close()


def metadato(db, k):
    row = db.execute("SELECT v FROM info WHERE k=?", (k,)).fetchone()
    return row[0] if row else ""


def meta(db, k, v):
    db.execute("INSERT OR REPLACE INTO info VALUES (?,?)", (k, v))


def via_libera(db):
    fino = float(metadato(db, "attendere_fino") or 0)
    if fino > time.time():
        raise Pausa("Il portale richiede di attendere fino al " +
                    datetime.fromtimestamp(fino).astimezone().strftime("%d/%m/%Y %H:%M %Z"), max(1, int(fino-time.time())+1))


def memorizza_pausa(db, errore):
    if errore.secondi:
        intervalli = (300, 600, 1200, 2400, 3600)
        livello = min(int(metadato(db, "runts_livello_attesa") or 0), len(intervalli) - 1)
        errore.secondi = max(errore.secondi, intervalli[livello])
        with db:
            meta(db, "attendere_fino", str(time.time() + errore.secondi))
            meta(db, "runts_livello_attesa", str(min(livello + 1, len(intervalli) - 1)))


def righe_elenco(path):
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Workbook contains no default style.*")
        wb = load_workbook(path, read_only=True, data_only=True)
    try:
        righe = iter(wb.worksheets[0].values)
        prima = next(righe, ())
        colonne = {str(v or "").splitlines()[0].strip().casefold(): i for i, v in enumerate(prima) if str(v or "").strip()}
        campi = ("codice fiscale", "repertorio", "denominazione", "sezione (*)", "provincia sede legale", "comune sede legale", "rete")
        if not set(campi).issubset(colonne):
            raise Struttura("Intestazioni dell'elenco nazionale non riconosciute.")
        indici = [colonne[n] for n in campi]
        for r in righe:
            vals = [r[i] if i < len(r) else None for i in indici]
            cf, rep, ente, nome_sezione, provincia, comune, flag = map(pulisci, vals)
            if not rep and not ente:
                continue
            try:
                rete = rete_si(flag)
            except ValueError as exc:
                raise Struttura(str(exc)) from exc
            tipo = sezione_runts(nome_sezione, rete)
            if not tipo:
                raise Struttura(f"Sezione RUNTS sconosciuta per il repertorio {rep}: {nome_sezione!r}.")
            if isinstance(vals[0], int):
                cf = cf.zfill(11)
            if not (re.fullmatch(r"[0-9]{11}|[A-Z0-9]{16}", cf) and rep.isdecimal() and ente):
                raise Struttura("Riga RUNTS con identificativi incompleti nell'elenco ufficiale.")
            ordine = sha256(("TerzoSettore.ai/1:" + cf).encode()).hexdigest()[:16]
            yield cf, rep, ente, tipo, provincia.upper(), comune, ordine, int(rete or tipo == "RETE")
    finally:
        wb.close()


def aggiorna_elenco(db, root, da_file=None):
    if da_file is None:
        via_libera(db)
    with TemporaryDirectory(dir=root, prefix="elenco_") as tmp:
        if da_file is None:
            print("Scarico l'elenco ufficiale degli iscritti...", flush=True)
            path = Path(tmp) / "enti.xlsx"
            try:
                data = Portale().elenco(path)
            except Pausa as exc:
                memorizza_pausa(db, exc)
                raise
            fonte = "RUNTS / Lista enti"
        else:
            path = Path(da_file)
            data = ""
            fonte = "File locale: " + path.name
        print("Indicizzo le sezioni RUNTS e le reti associative...", flush=True)
        with db:
            db.execute("DELETE FROM elenco")
            db.executemany("INSERT INTO elenco(cf,rep,ente,sezione,provincia,comune,ordine,rete) VALUES (?,?,?,?,?,?,?,?)", righe_elenco(path))
            tipi = dict(db.execute("SELECT sezione,count(*) FROM elenco GROUP BY sezione"))
            if not tipi:
                raise Struttura("Elenco ufficiale privo di enti.")
            meta(db, "catalogo_schema", "2")
            # L'elenco può aggiornare identità, sezione e doppia iscrizione anche per enti già acquisiti.
            db.execute("""UPDATE coda SET (rep,ente,sezione,provincia,comune,rete)=
                       (SELECT rep,ente,sezione,provincia,comune,rete FROM elenco WHERE elenco.cf=coda.cf)
                       WHERE EXISTS (SELECT 1 FROM elenco WHERE elenco.cf=coda.cf)""")
            meta(db, "data_elenco", data)
            meta(db, "lettura_elenco", adesso())
            meta(db, "fonte_elenco", fonte)
            db.execute("DELETE FROM info WHERE k='runts_livello_attesa'")
        print(f"Elenco pronto: {sum(tipi.values()):,} enti distinti. {data}")


def assicura_elenco(db, root):
    presente = db.execute("SELECT 1 FROM elenco LIMIT 1").fetchone()
    ultima = metadato(db, "lettura_elenco")
    lettura_oggi = bool(ultima) and datetime.fromisoformat(ultima).astimezone().date() == datetime.now().astimezone().date()
    scelto_da_file = metadato(db, "fonte_elenco").startswith("File locale:")
    if not presente or metadato(db, "catalogo_schema") != "2" or not (lettura_oggi or scelto_da_file):
        aggiorna_elenco(db, root)


BASE_COLS = "cf,rep,ente,sezione,provincia,comune,rete"


def lotto(db, root, aps, odv, provincia="", quote=None):
    assicura_elenco(db, root)
    scelti = []
    quanti = {}
    data_elenco = metadato(db, "data_elenco")
    with db:
        for sezione, numero in (quote if quote is not None else {"APS": aps, "ODV": odv}).items():
            righe = db.execute(f"""
                SELECT {BASE_COLS} FROM elenco e WHERE (sezione=? OR (?='RETE' AND rete=1))
                AND (?='' OR provincia=?)
                AND NOT EXISTS (SELECT 1 FROM coda c WHERE c.cf=e.cf)
                AND NOT EXISTS (SELECT 1 FROM storico s WHERE s.cf=e.cf)
                ORDER BY ordine,cf LIMIT ?
            """, (sezione, sezione, provincia, provincia, numero)).fetchall()
            db.executemany(f"INSERT INTO coda({BASE_COLS},data_elenco) VALUES (?,?,?,?,?,?,?,?)",
                           ((*r, data_elenco) for r in righe))
            scelti.extend(righe)
            quanti[sezione] = len(righe)
    print("Nuovi enti in coda:", ", ".join(f"{s} {n}" for s,n in quanti.items()), "·", provincia or "Italia")
    return scelti


def accoda_uno(db, root, cf=None, rep=None):
    assicura_elenco(db, root)
    r = db.execute("SELECT * FROM elenco WHERE cf=?" if cf else "SELECT * FROM elenco WHERE rep=?", (cf or rep,)).fetchone()
    if not r:
        raise Errore("Ente assente dall'elenco RUNTS caricato. Puoi aggiornare l'elenco.")
    with db:
        db.execute(f"INSERT INTO coda({BASE_COLS},data_elenco) VALUES (?,?,?,?,?,?,?,?) "
                   "ON CONFLICT(cf) DO UPDATE SET stato='in_coda',rep=excluded.rep,ente=excluded.ente,"
                   "sezione=excluded.sezione,provincia=excluded.provincia,comune=excluded.comune,rete=excluded.rete,"
                   "data_elenco=excluded.data_elenco",
                   (*[r[k] for k in BASE_COLS.split(",")], metadato(db, "data_elenco")))
    return r["cf"]


def evento(db, cf, stato, nota, *agg):
    ora = adesso()
    if stato in ("acquisito", "senza_statuto", "da_verificare"):
        db.execute("DELETE FROM info WHERE k='runts_livello_attesa'")
    db.execute("UPDATE coda SET stato=?,ultimo=?,nota=? WHERE cf=?", (stato, ora, nota, cf))
    if agg:
        db.execute("UPDATE coda SET numero_c02=? WHERE cf=?", (agg[0], cf))
    db.execute("INSERT INTO eventi(quando,cf,stato,nota) VALUES (?,?,?,?)", (ora, cf, stato, nota))


def salva(db, root, cf, path, dati, fonte, scheda, url, nome, data, aggiornamento, quando, presente):
    formato, pagine, nbyte, sha = dati
    rel = f"originali/{sha}.{formato.lower()}"
    dest = root / rel
    dest.parent.mkdir(exist_ok=True)
    if not dest.is_file() or impronta(dest) != sha:
        os.replace(path, dest)
    db.execute("""
        INSERT INTO documenti(cf,sha,formato,byte,pagine,percorso,fonte,scheda,download,nome_fonte,
                     data_riga,data_agg,acquisito,visto,presente) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ON CONFLICT(cf,sha) DO UPDATE SET visto=excluded.visto,presente=excluded.presente,
          fonte=excluded.fonte,scheda=excluded.scheda,download=excluded.download,
          nome_fonte=excluded.nome_fonte,data_riga=excluded.data_riga,data_agg=excluded.data_agg
          WHERE excluded.presente IS NOT NULL
        """, (cf, sha, formato, nbyte, pagine, rel, fonte, scheda, url, nome, data, aggiornamento, quando, quando, presente))


def acquisisci(db, root, portale, ente, limite_mb):
    scheda = portale.scheda(ente["cf"], ente["rep"], ente["sezione"], ente["rete"])
    cf = scheda.cf
    with TemporaryDirectory(prefix="acq_", dir=root) as tmp:
        righe, problemi = [], []
        for i, allegato in enumerate(scheda.allegati):
            path = Path(tmp) / str(i)
            if allegato.pulsante is None:
                problemi.append(f"Riga {allegato.riga} senza comando di download")
                continue
            try:
                url, nome = portale.file(scheda.pagina, allegato.pulsante, path, limite_mb)
            except (Pausa, Struttura):
                raise
            except Errore as exc:
                problemi.append(f"Riga {allegato.riga}: {exc}")
                continue
            try:
                dati = analizza(path)
            except Errore as exc:
                dati = ("BIN", None, path.stat().st_size, impronta(path))
                problemi.append(f"Riga {allegato.riga}, originale conservato: {exc}")
            righe.append((path, dati, url, nome, allegato.data))
        quando = adesso()
        with db:
            db.execute("UPDATE coda SET ente=?,comune=?,provincia=?,rete=? WHERE cf=?",
                       (scheda.ente, scheda.comune, scheda.provincia, int(scheda.rete), cf))
            if not problemi:
                db.execute("UPDATE documenti SET presente=0 WHERE cf=?", (cf,))
            else:
                db.execute("UPDATE documenti SET presente=NULL WHERE cf=?", (cf,))
            for path, dati, url, nome, data in righe:
                salva(db, root, cf, path, dati, "RUNTS pubblico", scheda.pagina.url.split("?")[0],
                      url, nome, data, scheda.aggiornamento, quando, 1)
            if problemi:
                stato, nota = "da_verificare", " | ".join(problemi)
            elif righe:
                stato = "acquisito"
                nota = f"{len(righe)} riga/e STATUTO C02, {len({r[1][3] for r in righe})} contenuti distinti"
            else:
                stato, nota = "senza_statuto", "Nessuna riga STATUTO C02 nella tabella documenti"
            evento(db, cf, stato, nota, len(scheda.allegati))
    return stato


def esegui(db, root, limite, cf=None, limite_mb=160):
    elementi = db.execute("SELECT * FROM coda WHERE stato IN ('in_coda','errore') "
                          "AND (?='' OR cf=?) ORDER BY tentativi, rowid LIMIT ?",
                          (cf or "", cf or "", limite)).fetchall()
    return elabora(db, root, elementi, limite_mb)


def elabora(db, root, elementi, limite_mb=160, portale=None):
    if not elementi:
        print("Coda vuota. Puoi preparare un nuovo lotto.")
        return 0
    via_libera(db)
    portale = portale or Portale()
    problemi = 0
    for idx, r in enumerate(elementi, 1):
        print(f"[{idx}/{len(elementi)}] {r['sezione']} · {r['ente']} · {r['cf']}", flush=True)
        with db:
            db.execute("UPDATE coda SET tentativi=tentativi+1 WHERE cf=?", (r["cf"],))
        try:
            esito = acquisisci(db, root, portale, r, limite_mb)
            print("  " + esito, flush=True)
        except (Pausa, Struttura) as exc:
            with db:
                evento(db, r["cf"], "errore", str(exc))
                if isinstance(exc, Pausa):
                    memorizza_pausa(db, exc)
            raise
        except (Identita, Errore) as exc:
            with db:
                evento(db, r["cf"], "da_verificare", str(exc))
            print("  da verificare:", exc, flush=True)
            problemi += 1
    return problemi


def importa_campione(db, root, origine):
    if not db.execute("SELECT 1 FROM storico LIMIT 1").fetchone():
        raise Errore("Nessun indice storico locale disponibile; il campione privato non è incluso.")
    origine = Path(origine)
    if origine.is_dir():
        candidati = ([origine] if (origine / "originali_RUNTS").is_dir() else
                     [p.parent for p in origine.glob("*/originali_RUNTS") if p.is_dir()])
        if len(candidati) != 1:
            raise Errore("Scegli la cartella del campione contenente originali_RUNTS oppure il suo ZIP.")
        base = candidati[0]
        apri = lambda rel: (base / rel).open("rb")
        archivio = None
    else:
        archivio = ZipFile(origine)
        prefissi = [str(PurePosixPath(n).parent.parent) for n in archivio.namelist() if n.endswith("dati/registro_fonti.json")]
        if len(prefissi) != 1:
            archivio.close()
            raise Errore("Il file non identifica il campione RUNTS del 16 novembre.")
        apri = lambda rel: archivio.open(str(PurePosixPath(prefissi[0]) / rel))
    n = 0
    try:
        with TemporaryDirectory(dir=root, prefix="import_") as tmp:
            for r in db.execute("SELECT * FROM storico ORDER BY cf").fetchall():
                esistente = db.execute("SELECT percorso FROM documenti WHERE cf=? AND sha=?", (r["cf"], r["sha"])).fetchone()
                if esistente and (root / esistente[0]).is_file() and impronta(root / esistente[0]) == r["sha"]:
                    continue
                path = Path(tmp) / "originale"
                with apri(r["percorso"]) as src, path.open("wb") as dest:
                    shutil.copyfileobj(src, dest)
                if path.stat().st_size != r["byte"] or impronta(path) != r["sha"]:
                    raise Errore(f"Originale diverso dal registro del pilota: {r['ente']}.")
                dati = analizza(path)
                with db:
                    db.execute("INSERT OR IGNORE INTO coda(cf,rep,ente,sezione,provincia,comune,stato) "
                               "VALUES (?,?,?,?,?,'','importato')",
                               tuple(r[k] for k in ("cf","rep","ente","sezione","provincia")))
                    salva(db, root, r["cf"], path, dati, "RUNTS · fascicolo 16/11/2026",
                          RICERCA + "/Ente", "", PurePosixPath(r["percorso"]).name, "",
                          r["data_agg"], r["giorno"], None)
                n += 1
    finally:
        if archivio:
            archivio.close()
    print(f"Importati {n} originali del campione dopo il confronto SHA-256.")


def verifica(db, root):
    errori = 0
    for r in db.execute("SELECT cf,sha,percorso FROM documenti"):
        p = root / r["percorso"]
        if not p.is_file() or impronta(p) != r["sha"]:
            errori += 1
            with db:
                evento(db, r["cf"], "errore", f"Ripristinare l'originale {r['sha']} dal backup o riacquisirlo.")
            print("File assente o alterato:", r["percorso"])
    print(f"Controllo SHA-256 terminato. Anomalie: {errori}.")
    return errori




def documenti(db):
    return db.execute("""SELECT c.sezione,c.ente,c.cf,c.rep,c.provincia,c.comune,c.rete,d.*
                         FROM documenti d JOIN coda c USING(cf) ORDER BY d.rowid""")


def esporta_fonti(db, root):
    precedenti = {}
    campione = Path(__file__).parent / "campione.csv"
    if campione.is_file():
        with campione.open(encoding="utf-8-sig", newline="") as f:
            precedenti = {(r["cf"], r["sha"]): r["id"] for r in csv.DictReader(f)}
    with NamedTemporaryFile("w", dir=root, encoding="utf-8", prefix="fonti_", delete=False) as f:
        tmp = Path(f.name)
    try:
        with tmp.open("w", encoding="utf-8") as f:
            f.write("[\n")
            for i, r in enumerate(documenti(db)):
                sec = r["sezione"]
                record = {
                    "id": precedenti.get((r["cf"], r["sha"]), f"RUNTS-REP{r['rep']}-{r['sha'][:12]}"),
                    "denominazione":r["ente"], "sezione":sec, "categorie":[sec,"RETE"] if r["rete"] and sec!="RETE" else [sec],
                    "rete_associativa":bool(r["rete"]), "cf":r["cf"], "repertorio":r["rep"],
                    "provincia":r["provincia"], "comune":r["comune"] or "", "document_type":r["titolo"],
                    "codice_documento":r["codice"], "original_format":r["formato"], "original_path":r["percorso"],
                    "sha256":r["sha"], "bytes":r["byte"], "pages":r["pagine"], "source_search":RICERCA,
                    "source_scheda":r["scheda"], "source_download":r["download"] or "", "access_date":r["acquisito"][:10],
                    "ultimo_riscontro":r["visto"], "presente_ultimo_controllo":None if r["presente"] is None else bool(r["presente"]),
                    "data_riga_documento":r["data_riga"] or "", "data_ultimo_agg_runts":r["data_agg"] or "",
                    "nome_file_fonte":r["nome_fonte"] or "", "provenienza":r["fonte"],
                }
                if i: f.write(",\n")
                json.dump(record, f, ensure_ascii=False, separators=(",",":"))
            f.write("\n]\n")
        os.replace(tmp, root / "registro_fonti.json")
    finally:
        tmp.unlink(missing_ok=True)


def esporta(db, root):
    esporta_fonti(db, root)
    wb = Workbook(write_only=True)
    dimensioni={}
    def foglio(nome, titoli):
        ws = wb.create_sheet(nome)
        ws.freeze_panes = "C2"
        dimensioni[nome]=[len(titoli),1]
        cells = []
        for i, titolo in enumerate(titoli, 1):
            ws.column_dimensions[get_column_letter(i)].width = 45 if titolo in ("Ente","Originale","Nota","SHA-256") else max(14,len(titolo)+3)
            cell = WriteOnlyCell(ws, value=titolo)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="134B54")
            cells.append(cell)
        ws.append(cells)
        return ws
    def riga(ws, values, link=None):
        dimensioni[ws.title][1]+=1
        cells=[]
        for idx, v in enumerate(values):
            cell=WriteOnlyCell(ws, value=v)
            if isinstance(v,str): cell.data_type="s"
            if idx==link:
                cell.hyperlink=v
                cell.style="Hyperlink"
            cells.append(cell)
        ws.append(cells)
    doc_cols=["Sezione","Ente","Codice fiscale","Repertorio","Originale","Rete associativa","Pagine","Byte","SHA-256",
              "Fonte","Acquisito","Ultimo riscontro","Presenza","Data riga","Agg. scheda","Nome file fonte","Pagina scheda","Percorso download"]
    ws=foglio("Documenti",doc_cols)
    for i,r in enumerate(documenti(db)):
        if i and i%40000==0: ws=foglio(f"Documenti {i//40000+1}",doc_cols)
        riga(ws,[r["sezione"],r["ente"],r["cf"],r["rep"],r["percorso"],"Sì" if r["rete"] else "No",r["pagine"],r["byte"],r["sha"],r["fonte"],
                 r["acquisito"],r["visto"],{None:"Da ricontrollare",1:"Presente",0:"Assente"}[r["presente"]],r["data_riga"],r["data_agg"],r["nome_fonte"],r["scheda"],r["download"]],4)
    ws=foglio("Coda",["Sezione","Ente","Codice fiscale","Repertorio","Rete associativa","Provincia","Comune","Stato","Tentativi","Ultimo esito UTC","Nota","Righe C02","Data elenco"])
    for r in db.execute("SELECT sezione,ente,cf,rep,CASE rete WHEN 1 THEN 'Sì' ELSE 'No' END,provincia,comune,stato,tentativi,ultimo,nota,numero_c02,data_elenco FROM coda ORDER BY rowid"):
        riga(ws,r)
    ws=foglio("Campione del 16 novembre",["Sezione","Ente","Codice fiscale","Repertorio","SHA-256","Copia locale"])
    for r in db.execute("SELECT s.sezione,s.ente,s.cf,s.rep,s.sha,d.percorso FROM storico s LEFT JOIN documenti d ON s.cf=d.cf AND s.sha=d.sha ORDER BY s.ente"):
        riga(ws,[*r[:5],"Sì" if r[5] and (root/r[5]).is_file() else "Solo indice"])
    with NamedTemporaryFile(dir=root, prefix="registro_", suffix=".xlsx", delete=False) as f:
        tmp=Path(f.name)
    try:
        for ws in wb.worksheets:
            ncol,nrighe=dimensioni[ws.title]
            ws.auto_filter.ref=f"A1:{get_column_letter(ncol)}{nrighe}"
        wb.save(tmp)
        os.replace(tmp,root/"Registro_statuti.xlsx")
    finally:
        tmp.unlink(missing_ok=True)
        wb.close()
