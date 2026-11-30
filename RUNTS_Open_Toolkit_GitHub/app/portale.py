"""Consultazione sequenziale delle sole pagine pubbliche RUNTS."""
from contextlib import contextmanager
from dataclasses import dataclass
from email.utils import parsedate_to_datetime
from http.client import IncompleteRead
from http.cookiejar import CookieJar
import re
import shutil
import socket
import ssl
import time
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urljoin, urlsplit
from urllib.request import HTTPRedirectHandler, HTTPCookieProcessor, Request, build_opener

from lxml import html

RICERCA = "https://servizi.lavoro.gov.it/runts/it-it/Ricerca-enti"
LISTA = "https://servizi.lavoro.gov.it/runts/it-it/Lista-enti"
from categorie import rete_si, sezione as sezione_runts

MIB = 1024 * 1024
HTTP_TEMPORANEI = {408, 425, 429, 500, 502, 503, 504, 520, 521, 522, 523, 524}


class Errore(Exception):
    """Problema leggibile dall'operatore."""


class Struttura(Errore):
    """La risposta non permette di interpretare il portale con certezza."""


class Pausa(Errore):
    def __init__(self, messaggio, secondi=0):
        super().__init__(messaggio)
        self.secondi = secondi


class Identita(Errore):
    """Identità o risultato della ricerca da verificare."""


def pulisci(valore):
    return " ".join(str(valore or "").split())


def indirizzo(url):
    u = urlsplit(url)
    if (u.scheme != "https" or u.hostname != "servizi.lavoro.gov.it" or
            u.port not in (None, 443) or u.username or u.password or
            not u.path.lower().startswith("/runts/")):
        raise Struttura("Il portale indirizza fuori dalle pagine pubbliche RUNTS attese.")
    return url


class Reindirizzamenti(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return super().redirect_request(req, fp, code, msg, headers, indirizzo(newurl))


def attesa_server(valore):
    if not valore:
        return 0
    if valore.isdigit():
        return int(valore)
    try:
        return max(0, int(parsedate_to_datetime(valore).timestamp() - time.time()) + 1)
    except (ValueError, TypeError, OverflowError):
        return 0


@dataclass
class Pagina:
    url: str
    albero: object


@dataclass
class Allegato:
    pulsante: object
    data: str
    riga: int
    codice: str = "C02"
    titolo: str = "STATUTO"


@dataclass
class Scheda:
    cf: str
    repertorio: str
    ente: str
    sezione: str
    provincia: str
    comune: str
    aggiornamento: str
    pagina: Pagina
    allegati: list
    rete: bool = False


def elemento(root, tag, suffisso, attributo="id"):
    for node in root.iter(tag):
        if node.get(attributo, "").endswith(suffisso):
            return node
    return None


class Portale:
    def __init__(self, pausa=1.25, timeout=55):
        self.sessione = build_opener(Reindirizzamenti(), HTTPCookieProcessor(CookieJar()))
        self.sessione.addheaders = [("User-Agent", "TerzoSettore.ai/1.1.2 (consultazione pubblica RUNTS)")]
        self.pausa, self.timeout = pausa, timeout
        self.ultima = 0.0

    @contextmanager
    def apri(self, url, dati=None, provenienza=None):
        time.sleep(max(0.0, self.pausa - (time.monotonic() - self.ultima)))
        req = Request(indirizzo(url), data=dati, headers={"Referer": provenienza} if provenienza else {})
        try:
            with self.sessione.open(req, timeout=self.timeout) as r:
                indirizzo(r.geturl())
                if r.headers.get("cf-mitigated", "").casefold() == "challenge":
                    raise Pausa("Verifica di accesso richiesta dal portale. Acquisizione sospesa.")
                yield r
        except HTTPError as exc:
            n = exc.code
            try:
                if exc.headers.get("cf-mitigated", "").casefold() == "challenge":
                    raise Pausa(f"HTTP {n}: verifica di accesso richiesta dal portale. Acquisizione sospesa.") from exc
                attesa = 0
                if n in HTTP_TEMPORANEI:
                    attesa = max(300, attesa_server(exc.headers.get("Retry-After")))
                raise Pausa(f"Il portale ha risposto HTTP {n}. La coda resta salvata.", attesa) from exc
            finally:
                exc.close()
        except (URLError, TimeoutError, socket.timeout, ConnectionError, IncompleteRead) as exc:
            if isinstance(getattr(exc, "reason", exc), ssl.SSLCertVerificationError):
                raise Pausa("Impossibile verificare il certificato del portale. Acquisizione sospesa.") from exc
            raise Pausa(f"Connessione al RUNTS interrotta ({exc}).", 120) from exc
        finally:
            self.ultima = time.monotonic()

    def pagina(self, url, dati=None, provenienza=None):
        with self.apri(url, dati, provenienza) as r:
            corpo = r.read(10 * MIB + 1)
            if len(corpo) > 10 * MIB or b"<html" not in corpo[:4096].lower():
                raise Struttura("La risposta attesa era una pagina del RUNTS.")
            return Pagina(r.geturl(), html.fromstring(corpo, parser=html.HTMLParser(encoding="utf-8")))

    def invio(self, pagina, pulsante, extra=None):
        if pulsante is None or not pulsante.get("name"):
            raise Struttura("Il comando previsto manca dalla pagina pubblica.")
        forms = list(pulsante.iterancestors("form"))
        if len(forms) != 1:
            raise Struttura("Il modulo RUNTS non è identificabile.")
        f = forms[0]
        campi = dict(f.form_values())
        for i in f.xpath('.//input[@name and not(@disabled)]'):
            if i.get("type", "text").lower() in ("hidden", "text"):
                campi[i.get("name")] = i.get("value", "")
        campi.update(extra or {})
        nome = pulsante.get("name")
        if pulsante.get("type", "").lower() == "image":
            campi.update({nome + ".x": "6", nome + ".y": "6"})
        else:
            campi[nome] = pulsante.get("value", "")
        return indirizzo(urljoin(pagina.url, f.get("action") or pagina.url)), urlencode(campi).encode(), pagina.url

    def file(self, pagina, tasto, destinazione, limite_mb=160):
        url, dati, origine = self.invio(pagina, tasto)
        with self.apri(url, dati, origine) as r:
            mime = r.headers.get_content_type()
            if mime in ("text/html", "application/xhtml+xml"):
                raise Struttura("Il comando di download ha restituito una pagina HTML.")
            lunghezza = r.headers.get("Content-Length", "")
            totale = 0
            liberi = shutil.disk_usage(destinazione.parent).free - 1024 * MIB
            if lunghezza.isdigit() and int(lunghezza) > liberi:
                raise Pausa("Spazio insufficiente sul disco. Libera spazio e riapri SCARICA_TUTTO.cmd.")
            if limite_mb and lunghezza.isdigit() and int(lunghezza) > limite_mb * MIB:
                raise Errore(f"Allegato oltre il limite configurato di {limite_mb} MiB.")
            with destinazione.open("wb") as f:
                while blocco := r.read(256 * 1024):
                    totale += len(blocco)
                    if totale > liberi:
                        raise Pausa("Spazio insufficiente sul disco. La scheda resta in coda.")
                    if limite_mb and totale > limite_mb * MIB:
                        raise Errore(f"Allegato oltre il limite configurato di {limite_mb} MiB.")
                    if totale == len(blocco) and blocco[:512].lstrip().lower().startswith((b"<!doctype html", b"<html")):
                        raise Struttura("Il pulsante ha restituito HTML al posto del documento.")
                    f.write(blocco)
            if totale == 0 or (lunghezza.isdigit() and totale != int(lunghezza)):
                raise Pausa("Trasferimento incompleto. Il documento resta da acquisire.", 120)
            # I collegamenti dei download dipendono dalla sessione. Si conserva il percorso pubblico.
            return r.geturl().split("?")[0], r.headers.get_filename() or ""

    def elenco(self, destinazione):
        ricerca = self.pagina(RICERCA)
        link = next((a for a in ricerca.albero.iter("a") if pulisci(a.text_content()) == "Lista enti"), None)
        if link is None:
            raise Struttura("Collegamento a Lista enti non trovato.")
        lista = self.pagina(urljoin(ricerca.url, link.get("href")), provenienza=ricerca.url)
        righe = [r for r in lista.albero.xpath("//tr[td]") if
                 pulisci(r.xpath("./td")[0].text_content()).casefold() == "enti iscritti (formato excel)"]
        if len(righe) != 1:
            raise Struttura("Voce Excel degli enti iscritti non identificata.")
        r = righe[0]
        data = next((pul for c in r.xpath("./td") if re.fullmatch(r"\d\d/\d\d/\d{4}", pul := pulisci(c.text_content()))), "")
        self.file(lista, elemento(r, "input", "$btnScaricaDoc", "name"), destinazione)
        return data

    def scheda(self, cf, repertorio, sezione, rete=None):
        ricerca = self.pagina(RICERCA)
        campo = elemento(ricerca.albero, "input", "$txtCodiceFiscale", "name")
        if campo is None:
            raise Struttura("Campo Codice fiscale non trovato.")
        cerca = elemento(ricerca.albero, "input", "$btnRicercaEnti", "name")
        esito = self.pagina(*self.invio(ricerca, cerca, {campo.get("name"): cf}))
        tabella = elemento(esito.albero, "table", "_View_gvEnti")
        if tabella is None:
            msg = elemento(esito.albero, "span", "_lblNoResult")
            if msg is not None and pulisci(msg.text_content()):
                raise Identita("Nessun ente trovato per il codice fiscale.")
            raise Struttura("Tabella dei risultati non riconosciuta.")
        pulsanti = [i for i in tabella.iter("input") if i.get("name", "").endswith("$btnDettaglio")]
        if len(pulsanti) != 1:
            raise Identita(f"Risultati ottenuti per il codice fiscale: {len(pulsanti)}.")
        pagina = self.pagina(*self.invio(esito, pulsanti[0]))

        def campo_scheda(nome):
            node = elemento(pagina.albero, "span", "_spn" + nome)
            return pulisci(node.text_content()) if node is not None else ""

        cf_web, rep_web = campo_scheda("CodiceFiscale"), campo_scheda("Repertorio")
        try:
            rete_web = rete_si(campo_scheda("IscrizioneReteAssociativa"))
        except ValueError as exc:
            raise Identita(str(exc)) from exc
        tipo = sezione_runts(campo_scheda("Sezione"), rete_web)
        nome = campo_scheda("Denominazione")
        if not (cf_web and rep_web and nome):
            raise Struttura("Identificativi obbligatori assenti dalla scheda.")
        if cf != cf_web or repertorio != rep_web or tipo != sezione or (rete is not None and rete_web != bool(rete)):
            raise Identita("Codice fiscale, repertorio o sezione divergono fra elenco e scheda.")
        atti = elemento(pagina.albero, "table", "_gvAttiDocumenti")
        allegati = []
        if atti is None:
            # In assenza della tabella non si presume che lo statuto sia assente.
            raise Identita("Tabella Atti e documenti assente: controllare la scheda.")
        intestazioni = [pulisci(i.text_content()).casefold() for i in atti.xpath(".//tr[th][1]/th")]
        if any(x not in intestazioni for x in ("documento", "codice pratica", "data", "allegato")):
            raise Struttura("Le colonne di Atti e documenti sono cambiate.")
        for indice, r in enumerate(atti.xpath(".//tr[td]"), 1):
            celle = r.xpath("./td")
            if len(celle) != len(intestazioni):
                raise Struttura("Riga o paginazione documenti non riconosciuta.")
            campi = dict(zip(intestazioni, celle))
            descr = pulisci(campi["documento"].text_content()).upper()
            codice = pulisci(campi["codice pratica"].text_content()).upper()
            if descr != "STATUTO" and codice != "C02":
                continue
            if (descr, codice) != ("STATUTO", "C02"):
                raise Identita("Etichetta e codice documento non concordano.")
            b = elemento(campi["allegato"], "input", "$btnDownload", "name")
            allegati.append(Allegato(b, pulisci(campi["data"].text_content()), indice))
        return Scheda(cf_web, rep_web, nome, tipo, campo_scheda("ProvinciaSL"),
                      campo_scheda("ComuneSL"), campo_scheda("UltimoAggiornamentoStatutario"),
                      pagina, allegati, rete_web)
