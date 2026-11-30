"""Campagna nazionale su uno snapshot dell'elenco. La ripresa usa la stessa coda."""
import os
import shutil
import time
from datetime import datetime
from archivio import (BASE_COLS, Pausa, Portale, assicura_elenco, aggiorna_elenco, adesso,
                      elabora, esporta_fonti, meta, metadato)
from portale import Errore


def prepara(db, root, nuova=False):
    if metadato(db,"nazionale_avvio") and not nuova:
        return
    if nuova or metadato(db,"fonte_elenco")!="RUNTS / Lista enti":
        aggiorna_elenco(db,root)
    else:
        assicura_elenco(db,root)
    with db:
        db.execute("CREATE TABLE IF NOT EXISTS campagna_enti(cf TEXT PRIMARY KEY REFERENCES coda(cf))")
        db.execute("DELETE FROM campagna_enti")
        data = metadato(db,"data_elenco") or metadato(db,"lettura_elenco")[:10]
        db.execute(f"INSERT OR IGNORE INTO coda({BASE_COLS},data_elenco) SELECT {BASE_COLS},? FROM elenco",(data,))
        db.execute("INSERT INTO campagna_enti SELECT cf FROM elenco")
        # Visita ogni scheda della fotografia, comprese quelle del campione preesistente.
        db.execute("UPDATE coda SET stato='in_coda',tentativi=0,data_elenco=? WHERE cf IN (SELECT cf FROM campagna_enti)",(data,))
        meta(db,"nazionale_avvio",adesso())
        meta(db,"nazionale_elenco",data)
        meta(db,"nazionale_fine","")


def stato(db,root):
    gruppi=dict(db.execute("SELECT c.stato,count(*) FROM campagna_enti p JOIN coda c USING(cf) GROUP BY c.stato"))
    totale=sum(gruppi.values())
    aperti=gruppi.get("in_coda",0)+gruppi.get("errore",0)
    n=db.execute("SELECT count(*) FROM documenti").fetchone()[0]
    note=[f"Elenco RUNTS del {metadato(db,'nazionale_elenco')}",f"Ultimo aggiornamento (UTC) {adesso()}",
          f"Schede con esito {totale-aperti:,} / {totale:,}. Ancora in coda {aperti:,}.",
          f"Documenti presenti nell'archivio, incluse versioni precedenti: {n:,}."]
    note.extend(f"{k}: {v:,}" for k,v in sorted(gruppi.items()))
    fine_pausa = float(metadato(db, "attendere_fino") or 0)
    if fine_pausa > time.time():
        note.append("Attesa automatica fino al " + ora_locale(fine_pausa))
    note.append("Il registro JSON si aggiorna ogni 500 schede e alla chiusura ordinata. L'Excel completo si genera con ESPORTA_REGISTRO.cmd.")
    tmp=root/"Stato_nazionale.tmp"
    tmp.write_text("\n".join(note)+"\n",encoding="utf-8-sig")
    os.replace(tmp,root/"Stato_nazionale.txt")
    print(note[2],flush=True)
    return aperti


def ora_locale(istante):
    try:
        return datetime.fromtimestamp(istante).astimezone().strftime("%d/%m/%Y %H:%M:%S %Z")
    except (OSError, ValueError, OverflowError):
        return "termine del periodo di attesa indicato dal portale"


def attendi(pausa):
    print(f"{pausa} Ripresa automatica dal {ora_locale(time.time() + pausa.secondi)}. "
          "Lascia aperta questa finestra. Per interrompere premi Ctrl+C.", flush=True)
    # Blocchi brevi consentono Ctrl+C e seguono l'orologio anche dopo la sospensione del PC.
    scadenza = time.time() + pausa.secondi
    while (resto := scadenza - time.time()) > 0:
        time.sleep(min(resto, 30))


def prossimo_blocco(db, quanti):
    # Un secondo tentativo immediatamente dopo la pausa. Una scheda recidiva torna
    # al normale ordinamento per tentativi, permettendo la visita degli altri enti.
    prima = db.execute("""
        SELECT c.* FROM coda c JOIN campagna_enti p USING(cf)
        WHERE c.cf=(SELECT cf FROM eventi ORDER BY id DESC LIMIT 1)
          AND c.stato='errore' AND c.tentativi=1
    """).fetchone()
    escluso = prima["cf"] if prima else ""
    altre = db.execute("""
        SELECT c.* FROM coda c JOIN campagna_enti p USING(cf)
        WHERE c.stato IN ('in_coda','errore') AND c.cf<>?
        ORDER BY c.tentativi,c.rowid LIMIT ?
    """, (escluso, quanti - int(prima is not None))).fetchall()
    return ([prima] if prima else []) + altre


def nazionale(db,root,limite=None,nuova=False,limite_mb=0,riprova=False):
    while True:
        try:
            prepara(db,root,nuova)
            break
        except Pausa as exc:
            if not exc.secondi: raise
            attendi(exc)
    if riprova:
        with db:
            db.execute("UPDATE coda SET stato='in_coda' WHERE stato='da_verificare' AND cf IN (SELECT cf FROM campagna_enti)")
    portale=Portale()
    visitate=0
    ultime_fonti=0
    try:
        while stato(db,root):
            if limite is not None and visitate>=limite: break
            if shutil.disk_usage(root).free < 1024**3:
                raise Errore("Libera spazio sul disco e riapri SCARICA_TUTTO.cmd.")
            n=min(25,limite-visitate) if limite is not None else 25
            elementi=prossimo_blocco(db,n)
            try:
                elabora(db,root,elementi,limite_mb,portale)
                visitate+=len(elementi)
            except Pausa as exc:
                # Alcune schede del blocco possono essere già state salvate prima della pausa.
                ids=[r["cf"] for r in elementi]
                segnaposti=",".join("?" for _ in ids)
                visitate+=db.execute(f"SELECT count(*) FROM coda WHERE cf IN ({segnaposti}) AND stato NOT IN ('in_coda','errore')",ids).fetchone()[0]
                if not exc.secondi: raise
                stato(db,root)
                attendi(exc)
            if visitate-ultime_fonti>=500:
                esporta_fonti(db,root)
                ultime_fonti=visitate
        else:
            if not metadato(db,"nazionale_fine"):
                with db: meta(db,"nazionale_fine",adesso())
            print("Tutte le schede della campagna hanno un esito. Consulta le voci da_verificare.")
    finally:
        stato(db,root)
        esporta_fonti(db,root)
    return 0
