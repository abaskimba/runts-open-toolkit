"""Avvio da terminale e menu per Windows."""
from pathlib import Path
import argparse
import os
import re
import sqlite3
import sys
from zipfile import BadZipFile

APP = Path(__file__).resolve().parent
sys.path.insert(0, str(APP / "vendor"))
if os.name == "nt" and (APP.parent / "runtime").resolve() == Path(sys.executable).resolve().parent:
    sys.path.insert(0, str(APP / "vendor_win"))

from archivio import (accesso, accoda_uno, aggiorna_elenco, elabora, esegui, esporta, importa_campione,
                      lotto, metadato, verifica)
from portale import Errore
from categorie import ETICHETTE
from nazionale import nazionale


def numero(v):
    x = int(v)
    if x < 0:
        raise argparse.ArgumentTypeError("Inserire un intero maggiore o uguale a zero.")
    return x


def provincia(x):
    x = x.strip().upper()
    if x and not re.fullmatch(r"[A-Z]{2}", x):
        raise argparse.ArgumentTypeError("Usare la sigla di due lettere, ad esempio FI.")
    return x


def registro(db, root):
    try:
        esporta(db, root)
    except PermissionError:
        print("Registro Excel aperto o cartella non scrivibile. I dati sono nel database. "
              "Chiudi Excel e scegli Esporta registro.", file=sys.stderr)


def riepilogo(db):
    n, d, byte = db.execute("SELECT count(DISTINCT cf), count(*), "
                            "(SELECT coalesce(sum(byte),0) FROM (SELECT sha,max(byte) AS byte FROM documenti GROUP BY sha)) "
                            "FROM documenti").fetchone()
    h = db.execute("SELECT count(*) FROM storico").fetchone()[0]
    vecchi = db.execute("SELECT count(*) FROM storico s JOIN documenti d ON d.cf=s.cf AND d.sha=s.sha").fetchone()[0]
    attesa = db.execute("SELECT count(*) FROM coda WHERE stato IN ('in_coda','errore')").fetchone()[0]
    print(f"Archivio: {n} enti, {d} documenti, {byte/1024**2:.1f} MiB di originali. Coda aperta: {attesa}.")
    print(f"Campione storico: {h} impronte note, {vecchi} originali presenti nel registro locale.")
    if metadato(db, "lettura_elenco"):
        print("Elenco nazionale:", metadato(db, "data_elenco") or metadato(db, "lettura_elenco"),
              "·", metadato(db, "fonte_elenco"))
    for r in db.execute("SELECT stato,count(*) FROM coda GROUP BY stato ORDER BY stato"):
        print(f"  {r[0]}: {r[1]}")


def aggiorna_coda(db, limite):
    righe = db.execute("SELECT * FROM coda WHERE stato IN ('acquisito','senza_statuto','da_verificare','importato') "
                       "ORDER BY ultimo,cf LIMIT ?", (limite,)).fetchall()
    with db:
        db.executemany("UPDATE coda SET stato='in_coda' WHERE cf=?", ((r["cf"],) for r in righe))
    print(f"Enti rimessi in coda per il controllo delle versioni: {len(righe)}.")
    return righe


def chiedi_numero(titolo, default):
    while True:
        valore = input(f"{titolo} [{default}]: ").strip()
        if not valore or valore.isdecimal():
            return int(valore) if valore else default
        print("Inserisci un numero intero positivo o zero.")


def menu(db, root):
    while True:
        print("\nTerzoSettore.ai | Acquisizione statuti RUNTS")
        riepilogo(db)
        print("\n1  Avvia un nuovo lotto per sezione e provincia\n2  Riprendi la coda"
              "\n3  Acquisisci un ente per codice fiscale o repertorio\n4  Aggiorna l'elenco nazionale"
              "\n5  Importa un campione storico locale (opzionale)\n6  Verifica i file e rigenera il registro Excel"
              "\n7  Ricontrolla gli enti già esaminati\n8  Avvia o riprendi tutti gli enti italiani\n0  Esci")
        scelta = input("Scelta: ").strip()
        if scelta == "0":
            return
        try:
            if scelta == "1":
                quote = {k:chiedi_numero(v,0) for k,v in ETICHETTE.items()}
                prov = provincia(input("Provincia (INVIO per tutta Italia): "))
                preparati = lotto(db, root, 0, 0, prov, quote)
                if preparati:
                    elabora(db, root, preparati)
            elif scelta == "2":
                esegui(db, root, chiedi_numero("Numero massimo di enti da elaborare", 10))
            elif scelta == "3":
                s = input("Codice fiscale o numero di repertorio: ").strip().upper()
                if not s:
                    continue
                cf = accoda_uno(db, root, cf=s if len(s) >= 11 else None, rep=s if len(s) < 11 else None)
                esegui(db, root, 1, cf)
            elif scelta == "4":
                aggiorna_elenco(db, root)
            elif scelta == "5":
                s = input("Trascina qui lo ZIP o la cartella del campione e premi INVIO: ").strip().strip('"')
                if s:
                    importa_campione(db, root, s)
            elif scelta == "6":
                verifica(db, root)
            elif scelta == "8":
                nazionale(db,root)
            elif scelta == "7":
                n = chiedi_numero("Quanti enti ricontrollare, dal controllo più vecchio", 5)
                elabora(db, root, aggiorna_coda(db, n))
            else:
                continue
        except (Errore, OSError, BadZipFile, KeyError, sqlite3.Error, argparse.ArgumentTypeError) as exc:
            print("Operazione interrotta:", exc)
        finally:
            registro(db, root)
        print("Registro:", root / "Registro_statuti.xlsx")


def main():
    p = argparse.ArgumentParser(description="Acquisisce i documenti STATUTO C02 delle sette sezioni dal RUNTS pubblico.")
    p.add_argument("--archivio", type=Path, default=APP.parent/"Dati", help="cartella dati")
    sub = p.add_subparsers(dest="azione")
    sub.add_parser("menu")
    sub.add_parser("stato")
    a = sub.add_parser("nazionale"); a.add_argument("--max-enti", type=numero); a.add_argument("--max-mb", type=numero, default=0); a.add_argument("--nuova", action="store_true", help="aggiorna l’elenco e avvia un nuovo controllo nazionale")
    a.add_argument("--riprova",action="store_true",help="rimette in coda i soli casi da verificare, mantenendo i risultati acquisiti")
    a = sub.add_parser("elenco"); a.add_argument("--da-file", type=Path, help="Excel ufficiale già scaricato")
    for cmd in ("prepara","lotto"):
        a = sub.add_parser(cmd)
        for codice in ETICHETTE:
            a.add_argument("--"+codice.lower(), type=numero, default=None)
        a.add_argument("--provincia", type=provincia, default="")
        if cmd == "lotto":
            a.add_argument("--max-mb", type=numero, default=160)
    for cmd in ("esegui","ricontrolla"):
        a = sub.add_parser(cmd)
        a.add_argument("--limite", type=numero, default=10)
        a.add_argument("--max-mb", type=numero, default=160)
    a = sub.add_parser("ente"); g = a.add_mutually_exclusive_group(required=True)
    g.add_argument("--cf"); g.add_argument("--repertorio")
    a.add_argument("--max-mb", type=numero, default=160)
    sub.add_parser("esporta")
    sub.add_parser("verifica")
    a = sub.add_parser("importa"); a.add_argument("origine", type=Path)
    opt = p.parse_args()
    root = opt.archivio.expanduser().resolve()
    esito = 0
    with accesso(root) as db:
        if opt.azione in (None, "menu"):
            menu(db, root)
            return 0
        if opt.azione == "stato":
            riepilogo(db)
            return 0
        if opt.azione == "nazionale":
            return nazionale(db, root, opt.max_enti, opt.nuova, opt.max_mb, opt.riprova)
        try:
            if opt.azione == "elenco":
                aggiorna_elenco(db, root, opt.da_file)
            elif opt.azione in ("prepara", "lotto"):
                quote={k:getattr(opt,k.lower()) for k in ETICHETTE if getattr(opt,k.lower()) is not None}
                candidati = lotto(db, root, 3, 2, opt.provincia, quote or None)
                if opt.azione == "lotto":
                    esito = elabora(db, root, candidati, opt.max_mb)
            elif opt.azione in ("esegui", "ricontrolla"):
                if opt.azione == "ricontrolla":
                    esito = elabora(db, root, aggiorna_coda(db, opt.limite), opt.max_mb)
                else:
                    esito = esegui(db, root, opt.limite, limite_mb=opt.max_mb)
            elif opt.azione == "ente":
                cf = accoda_uno(db, root, opt.cf, opt.repertorio)
                esito = esegui(db, root, 1, cf, opt.max_mb)
            elif opt.azione == "verifica":
                esito = verifica(db, root)
            elif opt.azione == "importa":
                importa_campione(db, root, opt.origine)
        finally:
            if opt.azione == "esporta":
                esporta(db, root)
            else:
                registro(db, root)
    return 1 if esito else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nInterrotto. Per la campagna nazionale riapri SCARICA_TUTTO.cmd.", file=sys.stderr)
        sys.exit(130)
    except (Errore, OSError, KeyError, BadZipFile, sqlite3.Error) as exc:
        print("Operazione interrotta:", exc, file=sys.stderr)
        sys.exit(2)
