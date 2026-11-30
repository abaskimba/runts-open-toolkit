"""Sezioni RUNTS e indicatore aggiuntivo di iscrizione alla sezione reti."""
import unicodedata

ETICHETTE = {
    "ODV": "Organizzazioni di volontariato", "APS": "Associazioni di promozione sociale",
    "EF": "Enti filantropici", "IS": "Imprese sociali", "RETE": "Reti associative",
    "SMS": "Società di mutuo soccorso", "ETS": "Altri enti del Terzo settore",
}

def testo(valore):
    s = unicodedata.normalize("NFKD", str(valore or "").strip().upper())
    return " ".join("".join(c for c in s if not unicodedata.combining(c) and c not in "'’").split())

NOMI = {testo(nome): k for k, nome in ETICHETTE.items()}
NOMI.update({k: k for k in ETICHETTE})

def rete_si(valore):
    v = testo(valore)
    if v not in ("SI", "S", "1", "NO", "N", "0", "", "-"):
        raise ValueError("Valore del campo Rete sconosciuto: " + v)
    return v in ("SI", "S", "1")

def sezione(nome, rete):
    valore = testo(nome)
    if valore in ("", "-") and rete:
        return "RETE"
    return NOMI.get(valore)
