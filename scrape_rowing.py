#!/usr/bin/env python3
"""Agente Rowing – risultati del canottaggio olimpico (World Rowing -> Notion) (scheda 87)

Versione 0.3 (21/12/2026) · corregge a mano 40 nomi dei PDF (ATLETI_A_MANO)
Versione 0.2 (21/12/2026) · aggiunge le gare pubblicate solo in PDF (integrazioni_rowing.csv)
---------------------------------------------------------------------------
Legge dal servizio dati pubblico di worldrowing.com (JSON) le gare principali e le scrive nel
database Notion «🚣 Agente Rowing»: UNA RIGA PER EQUIPAGGIO E PER GARA (batteria, semifinale, finale…).

Specialità: le 15 di LA28, con i nomi ESATTI di «Disciplina» in Athletes:
    Rowing          M1x W1x M2- W2- M2x W2x M4- W4- M4x W4x M8+ W8+   (barche classiche, 2000 m)
    Rowing Coastal  CM1x CW1x CMix2x                                 (beach sprint)
Gare: Mondiali, Coppa del Mondo, Europei, World Rowing Beach Sprint Finals (solo senior, all'aperto).
Fuori: pesi leggeri, para, Under 19/23, master, indoor, e il coastal «endurance» (World Rowing Coastal
Championships): usa le stesse sigle CM1x/CW1x/CMix2x ma è una gara lunga, non olimpica.
Le gare che World Rowing pubblica solo in PDF (es. Asiatici, Africani, Giochi del Mediterraneo) si
leggono da «integrazioni_rowing.csv», preparato una volta dai PDF ufficiali. I loro atleti si
riconoscono nell'archivio World Rowing per nazione e nome, così hanno lo stesso «ID WR» delle altre gare.
Le gare importanti ancora senza dati sono elencate in fondo al rapporto (scheda 87 §3.2).

Regole:
- scrive SOLO righe nuove: non modifica e non cancella mai (regola 10 del README);
- «ID univoco» = WR|<codice competizione>|<codice RSC della gara>|<barca>, es.
  WR|WCH_2025_1|ROWMSCULL4------------FNL-000100|ITA. NON va mai cambiato;
- legge le righe già in Notion mese per mese (limite delle 10.000 righe) e due volte, in ordine
  diverso, perché Notion a volte ne nasconde qualcuna (README, regola 12).

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.
    In prova (DRY_RUN = true) possono mancare: l'agente legge il sito e prepara solo il rapporto.
Variabili del workflow:
    DRY_RUN          "true" = prova, non scrive
    TURNI            "tutti" = ogni gara · "finali" = solo le finali (A, B, C…)
    DATA_INIZIO      AAAA-MM-GG
    SOLO_GARA        facoltativo: testo del nome, oppure il codice (es. WCH_2025_1)
    SCRIVI_MANCANTI  "true" = scrive anche le righe «da controllare» (dopo un lancio interrotto)
Risultati del lancio: rapporto_rowing.txt e prova_rowing.csv (punto e virgola, si apre con Excel).
"""

import csv
import os
import re
import sys
import time
import unicodedata
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import requests

# ====================================================================== IMPOSTAZIONI
VERSIONE = "0.3"
CARTELLA = Path(".")
INTEGRAZIONI = Path(__file__).with_name("integrazioni_rowing.csv")   # gare trascritte dai PDF ufficiali
SITO = "https://worldrowing.com"
API = "https://world-rowing-api.soticcloud.net/stats/api"   # la stessa usata dalle pagine del sito
PAUSA = 1.0                 # secondi tra una richiesta e l'altra al sito (cortesia)
PAUSA_NOTION = 0.35         # secondi tra una scrittura e l'altra su Notion
TEMPO_MAX_MINUTI = float(os.getenv("TEMPO_MAX_MINUTI", "").strip() or 330)


def valore_campo(nome, predefinito=""):
    """Legge un campo del workflow. Nel campo va scritto solo il valore; tolgo comunque
    «solo_gara =» e le virgolette (errore già capitato con altri agenti, README §5)."""
    v = os.getenv(nome, "") or ""
    v = re.sub(rf"^\s*{nome}\s*[:=]\s*", "", v, flags=re.I).strip().strip("'\"").strip()
    return v or predefinito


NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)      # accetta anche il link completo
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo
DRY_RUN = valore_campo("DRY_RUN", "true").lower() != "false"
DATA_INIZIO = valore_campo("DATA_INIZIO", "2025-01-01")
SOLO_GARA = valore_campo("SOLO_GARA")
TURNI = valore_campo("TURNI", "tutti").lower()
SCRIVI_MANCANTI = valore_campo("SCRIVI_MANCANTI", "false").lower() == "true"

# Sigla della barca sul sito -> (Disciplina, Specialità, Gender, persone a bordo).
# «Disciplina» e «Specialità» hanno i valori esatti di «Sport» e «Disciplina» di Athletes.
BARCHE = {
    "M1x": ("Rowing", "Men's Single Sculls (M1x)", "Men", 1),
    "W1x": ("Rowing", "Women's Single Sculls (W1x)", "Women", 1),
    "M2-": ("Rowing", "Men's Pair (M2-)", "Men", 2),
    "W2-": ("Rowing", "Women's Pair (W2-)", "Women", 2),
    "M2x": ("Rowing", "Men's Double Sculls (M2x)", "Men", 2),
    "W2x": ("Rowing", "Women's Double Sculls (W2x)", "Women", 2),
    "M4-": ("Rowing", "Men's Four (M4-)", "Men", 4),
    "W4-": ("Rowing", "Women's Four (W4-)", "Women", 4),
    "M4x": ("Rowing", "Men's Quadruple Sculls (M4x)", "Men", 4),
    "W4x": ("Rowing", "Women's Quadruple Sculls (W4x)", "Women", 4),
    "M8+": ("Rowing", "Men's Eight (M8+)", "Men", 9),              # 8 vogatori + timoniere
    "W8+": ("Rowing", "Women's Eight (W8+)", "Women", 9),
    "CM1x": ("Rowing Coastal", "Men's Solo (CM1x)", "Men", 1),
    "CW1x": ("Rowing Coastal", "Women's Solo (CW1x)", "Women", 1),
    "CMix2x": ("Rowing Coastal", "Mixed Double Sculls (Mix2x)", "Mixed", 2),
}
GENERI = ("Men", "Women", "Mixed")

# Tipo di gara: (categoria del sito, testo che il nome deve contenere) -> «Livello»
LIVELLI = [
    ("World Rowing Championships", "World Rowing Championships", "Campionati del Mondo"),
    ("Coastal Championships", "World Rowing Beach Sprint Finals", "Campionati del Mondo"),
    ("World Rowing Cup", "World Rowing Cup", "Coppa del Mondo"),
    ("Continental Championships", "European Rowing Championships", "Campionati continentali"),
    ("Coastal Championships", "European Rowing Beach Sprint Championships", "Campionati continentali"),
    ("Olympics", "Olympic Games", "Giochi Olimpici"),
]
FUORI = re.compile(r"under|youth|junior|u19|u23|masters|universit|club|indoor|virtual|para", re.I)
# Gare importanti che nel servizio dati non hanno risultati: le elenco nel rapporto
SOLO_PDF = re.compile(r"(asian|african|americas?|oceania).*(championships|finals)|european rowing beach sprint|"
                      r"asian games|mediterranean games|pan american games|african games|asian rowing cup", re.I)

# Codice del turno dentro il codice RSC della gara (caratteri 23-26) -> «Turno»
TURNI_RSC = {"HEAT": "Heat", "PREL": "Preliminary Race", "REP-": "Repechage", "TTRL": "Time Trial",
             "8FNL": "Last 16", "QFNL": "Quarterfinal", "SFNL": "Semifinal", "FNL-": "Final"}
# DNS non partito · DNF ritirato · DSQ squalificato · EXC escluso · NT = lo scrivo io quando il sito dà
# l'ultimo posto SENZA tempo e senza dire perché. In tutti questi casi «Posizione» resta vuota.
STATI_NOTI = {"DNS", "DNF", "DSQ", "EXC", "NT"}
ORDINE_BARCA = {"b": 1, "2": 2, "3": 3, "4": 4, "5": 5, "6": 6, "7": 7, "s": 8, "c": 9}   # b = prua, s = capovoga

# Nomi ESATTI delle colonne del database (scheda 87 §7)
COLONNE = {
    "titolo": "Riga", "equipaggio": "Equipaggio", "noc": "NOC", "barca": "Barca", "idwr": "ID WR",
    "gender": "Gender", "disciplina": "Disciplina", "specialita": "Specialità",
    "turno": "Turno", "batteria": "Batteria", "posizione": "Posizione", "stato": "Stato", "tempo": "Tempo",
    "partenti": "Partenti", "finale": "Piazzamento finale",
    "torneo": "Torneo", "livello": "Livello", "data": "Data", "fonte": "Fonte", "uid": "ID univoco",
}

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_TOKEN}",
    "Notion-Version": "2022-06-28",          # stessa versione degli altri agenti dei risultati
    "Content-Type": "application/json",
}

INIZIO_LANCIO = time.time()
righe_rapporto = []
sessione = requests.Session()
sessione.headers.update({
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    "User-Agent": f"agente-rowing-LA28/{VERSIONE} (+https://github.com/vier80/agente-rowing)",
    "Accept": "application/json",
})
richieste_fatte = 0
errori_sito = []


# ====================================================================== PICCOLI AIUTI
def log(testo=""):
    """Stampa nel log di GitHub e conserva la riga per il rapporto."""
    print(testo, flush=True)
    righe_rapporto.append(str(testo))


def minuti():
    return (time.time() - INIZIO_LANCIO) / 60


def pulisci(testo):
    """Toglie tabulazioni e spazi doppi."""
    return re.sub(r"\s+", " ", str(testo) if testo is not None else "").strip()


def nome_di(oggetto):
    """Il sito chiama il nome a volte «DisplayName» e a volte «displayName»."""
    return pulisci((oggetto or {}).get("DisplayName") or (oggetto or {}).get("displayName"))


def scrivi_tempo(valore):
    """'00:05:48.08' -> '5:48.08'. Zero ('00:00:00.00', '00:0') = nessun tempo -> ''."""
    m = re.fullmatch(r"(\d{1,2}):(\d{2}):(\d{2}(?:\.\d{1,3})?)", pulisci(valore))
    if not m or not re.search(r"[1-9]", valore):
        return ""
    ore, primi, secondi = int(m[1]), int(m[2]), m[3]
    return f"{ore}:{primi:02d}:{secondi}" if ore else f"{primi}:{secondi}"


def nome_torneo(c):
    """Nome per il select «Torneo»: senza virgole, con il paese. L'anno è già nel nome del sito."""
    paese = (((c.get("venue") or {}).get("country")) or {}).get("CountryCode") or "?"
    n = nome_di(c).replace(",", " ")
    if not re.search(r"\b20\d{2}\b", n):
        n = f"{c['StartDate'][:4]} {n}"
    coda = f" ({paese})"
    return pulisci(n)[:100 - len(coda)].rstrip() + coda


def pagina_evento(c):
    """Indirizzo della pagina della gara su worldrowing.com (nome in minuscolo, trattini al posto degli spazi)."""
    n = unicodedata.normalize("NFKD", nome_di(c)).encode("ascii", "ignore").decode().lower()
    n = re.sub(r"['\",.]", "", n)
    return f"{SITO}/event/{re.sub(r'[^a-z0-9]+', '-', n).strip('-')}/"


def livello_di(c):
    """«Livello» della gara, oppure '' se non ci interessa."""
    nome, categoria = nome_di(c), nome_di((c.get("competitionType") or {}).get("competitionCategory"))
    if FUORI.search(nome):
        return ""
    return next((liv for cat, testo_, liv in LIVELLI if cat == categoria and testo_.lower() in nome.lower()), "")


def turno_di(gara):
    """(Turno, numero). 'FNL-000100' -> ('Final A', None) · 'HEAT000300' -> ('Heat', 3).
    Le «Gold/Bronze Medal Race» del beach sprint hanno i codici delle finali A e B."""
    rsc, nome = gara.get("RscCode") or "", nome_di(gara)
    codice, numero = rsc[22:26], rsc[26:30]
    numero = int(numero) if numero.isdigit() else None
    if re.search(r"time\s*trial", nome, re.I):          # nel 2026 il codice è PREL, nel 2025 TTRL
        return "Time Trial", numero
    turno = TURNI_RSC.get(codice)
    if turno == "Final":
        return f"Final {chr(64 + numero)}" if numero and numero <= 26 else "Final A", None
    if turno:
        return turno, numero
    return nome_di(gara.get("racePhase")) or "?", numero


def equipaggio_di(barca):
    """Persone a bordo, dalla prua al capovoga, timoniere per ultimo. In 97 barche il sito ripete due o tre
    volte le stesse persone: le conto una volta sola. Restituisce (lista di (nome, codice), quante mancano)."""
    viste, senza_nome = {}, 0
    for posto, a in enumerate(barca.get("raceBoatAthletes") or []):
        p = a.get("person")
        if not p:
            senza_nome += 1
            continue
        nome = pulisci(f"{p.get('LastName') or ''} {p.get('FirstName') or ''}") or nome_di(p).replace(",", "")
        ordine = ORDINE_BARCA.get(pulisci(a.get("boatPosition")).lower(), 50)
        viste.setdefault(a.get("personId") or p.get("id"), (ordine, posto, nome, str(p.get("OVRCode") or "")))
    return [(nome, codice) for _, _, nome, codice in sorted(viste.values())], senza_nome


# ====================================================================== SITO WORLD ROWING
def chiama(percorso, parametri=None):
    """Una chiamata al servizio dati con 3 tentativi. Restituisce il JSON (oppure None)."""
    global richieste_fatte
    errore = ""
    for tentativo in range(1, 4):
        try:
            r = sessione.get(API + percorso, params=parametri, timeout=90)
            richieste_fatte += 1
            time.sleep(PAUSA)
            if r.status_code == 200:
                try:
                    return r.json()
                except ValueError:
                    errore = "risposta non JSON"
            else:
                errore = f"HTTP {r.status_code}"
                if r.status_code in (401, 403, 404):      # inutile insistere
                    break
        except requests.RequestException as e:
            errore = f"{type(e).__name__}: {e}"
        time.sleep(3 * tentativo)
    errori_sito.append(f"{percorso} {parametri or ''}: {errore}")
    return None


def tutte_le_pagine(percorso, parametri, quanti=100):
    """Il servizio dà «quanti» elementi per volta: legge tutte le pagine (None se una manca)."""
    elementi, pagina = [], 1
    while True:
        dati = chiama(percorso, {**parametri, "paginate": quanti, "page": pagina})
        if dati is None:
            return None
        elementi += dati.get("data") or []
        meta = dati.get("meta") or {}
        if pagina >= int(meta.get("last_page") or 1):
            # elementi con la stessa ora potrebbero spostarsi da una pagina all'altra: controllo il totale
            unici = len({e.get("id") for e in elementi})
            if meta.get("total") is not None and unici != int(meta["total"]):
                errori_sito.append(f"{percorso} {parametri}: letti {unici} elementi su {meta['total']}")
            return elementi
        pagina += 1


def elenco_gare(da_csv):
    """Competizioni del perimetro già concluse. Restituisce anche quelle importanti senza risultati nel sito.
    «da_csv» = codici delle gare già nel file delle integrazioni: per quelle vale il file (se un giorno il
    sito le pubblicasse, avrebbero ID diversi e creerebbero doppioni)."""
    oggi = date.today().isoformat()
    tutte = tutte_le_pagine("/competition", {
        "filter[StartDate]": DATA_INIZIO + "T00:00:00Z", "filterOptions[StartDate]": "greaterThanEqualTo",
        "include": "competitionType,competitionType.competitionCategory,venue,venue.country",
        "sort[StartDate]": "asc"})
    if tutte is None:
        sys.exit(f"ERRORE: World Rowing non dà l'elenco delle gare ({errori_sito[-1]}).")
    gare, da_pdf = [], []
    for c in tutte:
        fine = (c.get("EndDate") or c.get("StartDate") or "")[:10]
        if not fine or fine >= oggi:
            continue                                       # futura o in corso: si legge quando è finita
        if SOLO_GARA and SOLO_GARA.lower() not in nome_torneo(c).lower() and SOLO_GARA != c.get("CompetitionCode"):
            continue
        if c.get("CompetitionCode") in da_csv:
            continue
        if livello_di(c) and c.get("HasResults"):
            gare.append(c)
        elif SOLO_PDF.search(nome_di(c)) and not FUORI.search(nome_di(c)):
            da_pdf.append(c)
    log(f"  {len(tutte)} gare nell'elenco del sito dal {DATA_INIZIO}, {len(gare)} da leggere")
    return sorted(gare, key=lambda c: (c["EndDate"], c["CompetitionCode"])), da_pdf


def piazzamenti(gare_barca, disciplina):
    """Piazzamento finale di ogni barca di una specialità, dalle finali: {barca: posto}.
    Barche classiche: finale A = posti 1-6, finale B dal 7° in poi, e così via (controllato con la classifica
    ufficiale dei Mondiali 2025). Se UNA sola barca è rimasta fuori dalle finali, è l'ultima.
    Beach sprint: solo i primi 4 (finale A e finale B); per gli altri lascio vuoto."""
    posti, base = {}, 0
    finali = sorted((g for g in gare_barca if turno_di(g)[0].startswith("Final ")), key=lambda g: turno_di(g)[0])
    if disciplina == "Rowing Coastal":
        finali = [g for g in finali if turno_di(g)[0] in ("Final A", "Final B")]
    for g in finali:
        barche = g.get("raceBoats") or []
        for b in barche:
            if b.get("Rank"):
                posti[nome_di(b)] = base + int(b["Rank"])
        base += len(barche)
    if disciplina == "Rowing" and finali:
        fuori = {nome_di(b): b for g in gare_barca for b in g.get("raceBoats") or [] if nome_di(b) not in posti}
        if len(fuori) == 1 and len(posti) == base:
            nome, b = next(iter(fuori.items()))
            if not b.get("invalidMarkResultCode"):         # chi non è partito o si è ritirato resta senza posto
                posti[nome] = base + 1
    return posti


def leggi_gara(c):
    """Tutte le righe delle 15 specialità olimpiche di una competizione."""
    righe, note = [], []
    gare = tutte_le_pagine("/race", {
        "filter[event.competitionId]": c["id"], "sort[Date]": "asc",
        "include": "racePhase,raceStatus,event.boatClass,raceBoats.raceBoatAthletes.person,"
                   "raceBoats.invalidMarkResultCode,raceBoats.country"})
    if gare is None:
        return righe, ["risultati non letti"]
    torneo, livello, fonte = nome_torneo(c), livello_di(c), pagina_evento(c)
    per_barca, viste = {}, set()
    for g in gare:
        sigla = nome_di((g.get("event") or {}).get("boatClass"))
        if sigla not in BARCHE or g["id"] in viste:
            continue
        viste.add(g["id"])
        # Agli Europei 2025 ci sono 19 gare «Scheduled» mai disputate, con barche extraeuropee: dati di
        # prova del sito. Tengo solo le gare ufficiali.
        stato_gara = nome_di(g.get("raceStatus"))
        if stato_gara != "Official":
            note.append(f"{sigla} {nome_di(g)}: gara «{stato_gara or 'senza stato'}», saltata")
            continue
        per_barca.setdefault(sigla, []).append(g)
    for sigla, elenco in per_barca.items():
        disciplina, specialita, gender, persone = BARCHE[sigla]
        posti = piazzamenti(elenco, disciplina)
        for g in elenco:
            turno, batteria = turno_di(g)
            if TURNI == "finali" and not turno.startswith("Final "):
                continue
            if turno == "?" or not g.get("RscCode"):
                note.append(f"{sigla} {nome_di(g)}: turno non riconosciuto, saltata")
                continue
            barche = g.get("raceBoats") or []
            for b in barche:
                barca, noc = nome_di(b), pulisci((b.get("country") or {}).get("CountryCode"))
                gente, senza_nome = equipaggio_di(b)
                if len(gente) != persone:
                    note.append(f"{sigla} {turno} {batteria or ''}: {barca} ha {len(gente)} persone su {persone}"
                                + (f" ({senza_nome} senza nome sul sito)" if senza_nome else ""))
                tempo = scrivi_tempo(b.get("ResultTime") or "")
                stato = nome_di(b.get("invalidMarkResultCode")).upper() or ("" if tempo else "NT")
                nomi = " / ".join(n for n, _ in gente)
                chi = f"{gente[0][0]} ({barca})" if persone == 1 and gente else barca
                righe.append({
                    "Riga": " · ".join((chi, sigla, f"{turno} {batteria}" if batteria else turno, torneo)),
                    "Equipaggio": nomi, "NOC": noc, "Barca": barca,
                    "ID WR": ",".join(k for _, k in gente if k),
                    "Gender": gender, "Disciplina": disciplina, "Specialità": specialita,
                    "Turno": turno, "Batteria": batteria,
                    "Posizione": int(b["Rank"]) if b.get("Rank") and not stato else None,
                    "Stato": stato, "Tempo": tempo, "Partenti": len(barche),
                    "Piazzamento finale": posti.get(barca),
                    # DateString ha il giorno LOCALE; Date è in ora di Greenwich (in Cina può cambiare giorno)
                    "Torneo": torneo, "Livello": livello, "Data": (g.get("DateString") or g["Date"])[:10],
                    "Fonte": fonte,
                    # ID univoco: NON va mai cambiato (creerebbe doppioni)
                    "ID univoco": f"WR|{c['CompetitionCode']}|{g['RscCode'].rstrip('-')}|{barca}",
                })
    return righe, note


# ====================================================================== GARE DAI PDF
def codice_gara(uid):
    """'WR|ERBSC_2026_1|PDF-CM1x-…|ITA' -> 'ERBSC_2026_1'"""
    return uid.split("|")[1]


def leggi_integrazioni():
    """Righe di integrazioni_rowing.csv, con le stesse chiavi delle righe lette dal sito."""
    if not INTEGRAZIONI.exists():
        log("File integrazioni_rowing.csv assente: leggo solo il servizio dati.")
        return []
    righe = []
    with open(INTEGRAZIONI, encoding="utf-8-sig", newline="") as f:
        for x in csv.DictReader(f, delimiter=";"):
            sigla = x.pop("Barca sito")
            disciplina, specialita, gender, persone = BARCHE[sigla]
            r = {**x, "Disciplina": disciplina, "Specialità": specialita, "Gender": gender, "ID WR": ""}
            for chiave in ("Batteria", "Posizione", "Partenti", "Piazzamento finale"):
                r[chiave] = int(x[chiave]) if x[chiave] else None
            chi = f"{r['Equipaggio']} ({r['Barca']})" if persone == 1 and r["Equipaggio"] else r["Barca"]
            turno = f"{r['Turno']} {r['Batteria']}" if r["Batteria"] else r["Turno"]
            r["Riga"] = " · ".join((chi, sigla, turno, r["Torneo"]))
            r["sigla"] = sigla
            righe.append(r)
    return righe


def parole(nome):
    """'PEÑAREDONDO Rynjie-Gaquit' -> {'PENAREDONDO', 'RYNJIE', 'GAQUIT'}: senza accenti, ordine e trattini."""
    n = unicodedata.normalize("NFKD", nome.replace("ø", "o").replace("Ø", "O").replace("ł", "l").replace("Ł", "L"))
    return frozenset(re.findall(r"[A-Z]+", n.encode("ascii", "ignore").decode().upper()))


# Nomi scritti male nei PDF, o doppi nell'archivio World Rowing: qui il codice giusto è deciso a mano.
# Controllati uno per uno il 21/12/2026 (nazione, genere, anno di nascita, gare fatte): scheda 87 §3.2.
ATLETI_A_MANO = {
    ("ALG", "AISSANI Difallah"): "62625",
    ("ALG", "BOUCHAMMA Yassine"): "60255",
    ("ALG", "BOUKHOUS Sidi Med Cherif"): "58284",
    ("ALG", "FATAH Mohamed"): "54355",
    ("ALG", "FATAH Mohamed Aymen"): "54355",
    ("ALG", "FATAH Mohammed Aymene"): "54355",
    ("ALG", "FATEH Aymen"): "54355",
    ("ALG", "MEGUEDAD Lilya"): "57571",
    ("ALG", "ZOUAD Abdennour"): "48804",
    ("BRA", "PASSAOLD FILHO Daniel"): "59394",
    ("CHI", "HOSTETTER Christina"): "51992",
    ("CHN", "ZHAO Yechang"): "65775",
    ("CIV", "FRANCK NDRI Kouadio"): "53746",
    ("EGY", "ABDULLATIF Maryam"): "53488",
    ("EGY", "ELBANNA AbdelKhalek"): "45411",
    ("EGY", "ELBANNA Abdelkhalek"): "45411",
    ("ESA", "CALVO Karla Maria"): "47506",
    ("GBR", "BUCHAN Cam"): "44348",
    ("HON", "AVILA GONZALEZ Elian"): "60447",
    ("INA", "AISAH NABILA"): "62555",
    ("INA", "DENDRI MAULIDZAR AL GHIFFARI"): "49681",
    ("INA", "PATTIPEIHULU Arni Silva"): "65007",
    ("IRQ", "AL-NUAMI Mohammed Kareem"): "62699",
    ("KAZ", "ANZHELA POLYNINA"): "60427",
    ("KSA", "QADRI HASAN"): "56442",
    ("KUW", "ALFAQAAN Soaad"): "55155",
    ("PER", "HAMANN SLATAR Geronimo"): "49458",
    ("PHI", "PANGANTAO Darly"): "65772",
    ("RSA", "KNEALE Alexia"): "63772",
    ("SUD", "AHMED Abdallah"): "58553",
    ("SWE", "BRUHN CARLSSON Marta"): "58489",
    ("TUN", "BEN HAMOUDA Fedi"): "57658",
    ("TUN", "DHAOUIDI Selma"): "45592",
    ("TUN", "SBEITEYA Heni"): "53745",
    ("TUN", "ZAMALI Sarra"): "51390",
    ("TUN", "ZAMMELI Amina"): "60261",
    ("TUN", "ZAMMELI Sarra"): "51390",
    ("USA", "EDWARD Luke"): "59968",
    ("USA", "HINLEY Elisabeth"): "56475",
    ("VIE", "HUE PHAM THI"): "42607",
}


def cerca_atleta(nome, candidati, attivi, solo_esatti=False):
    """Atleta dell'archivio con lo stesso nome. «candidati» = [(parole, nome, codice)] della stessa nazione.
    Prima cerco le stesse identiche parole; poi accetto un nome più lungo o più corto dell'altro, purché
    abbiano almeno due parole in comune (es. «NTOUSKOS Stefanos» e «NTOUSKOS Stefanos Georgios»). Se restano
    più persone scelgo chi ha già gareggiato dal 2025 («attivi»); se il dubbio resta, nessuna.
    «solo_esatti» per il Vietnam: «LE Thi Hien» e «LE Thi Thu Hien» sono due persone diverse."""
    p = parole(nome)
    prove = [lambda q: q == p, lambda q: len(q & p) >= 2 and (q <= p or p <= q)]
    for prova in prove[:1] if solo_esatti else prove:
        trovati = {codice: n for q, n, codice in candidati if prova(q)}
        if len(trovati) > 1:
            trovati = {c: n for c, n in trovati.items() if c in attivi} or trovati
        if len(trovati) == 1:
            codice, n = next(iter(trovati.items()))
            return n, codice
        if trovati:
            return None, "dubbio: " + ", ".join(f"{n} [{c}]" for c, n in trovati.items())
    return None, "non trovato"


def abbina_atleti(righe, attivi):
    """Scrive «ID WR» e il nome ufficiale nelle righe dei PDF. Restituisce False se l'archivio non risponde:
    in quel caso le righe NON vanno scritte (resterebbero per sempre senza codice)."""
    paesi = tutte_le_pagine("/country", {})
    if paesi is None:
        return False
    id_paese = {x.get("CountryCode"): x["id"] for x in paesi}
    archivio, esiti = {}, {}
    for noc in sorted({r["NOC"] for r in righe if r["Equipaggio"]}):
        persone = tutte_le_pagine("/person", {"filter[countryId]": id_paese[noc]}, 1000) if noc in id_paese else []
        if persone is None:
            return False
        archivio[noc] = []
        for x in persone:
            anno = (x.get("BirthDate") or "")[:4]
            if not x.get("OVRCode") or (anno.isdigit() and int(anno) < 1970 and str(x["OVRCode"]) not in attivi):
                continue                                       # atleti di altre epoche: solo confusione
            nome = pulisci(f"{x.get('LastName') or ''} {x.get('FirstName') or ''}")
            archivio[noc].append((parole(nome), nome, str(x["OVRCode"])))
    for r in righe:
        nomi, codici = [], []
        for nome in (n for n in r["Equipaggio"].split(" / ") if n):
            chiave = (r["NOC"], nome)
            if chiave not in esiti:
                a_mano = ATLETI_A_MANO.get(chiave)
                trovato = next(((n, c) for _, n, c in archivio[r["NOC"]] if c == a_mano), None)
                esiti[chiave] = trovato or cerca_atleta(nome, archivio[r["NOC"]], attivi, r["NOC"] == "VIE")
                if a_mano and not trovato:
                    log(f"    ⚠ {r['NOC']} {nome}: il codice {a_mano} non è più nell'archivio")
            ufficiale, codice = esiti[chiave]
            nomi.append(ufficiale or nome)
            codici.append(codice if ufficiale else "")
        r["Equipaggio"] = " / ".join(nomi)
        # chi non ha codice lascia il posto vuoto («,58790»), così i codici restano nell'ordine dei nomi
        r["ID WR"] = ",".join(codici) if any(codici) else ""
        if BARCHE[r["sigla"]][3] == 1 and nomi:
            r["Riga"] = f"{nomi[0]} ({r['Barca']}) · " + r["Riga"].split(" · ", 1)[1]
    persi = {k: e for k, (n, e) in esiti.items() if not n}
    log(f"Atleti dei PDF: {len(esiti)} · riconosciuti nell'archivio World Rowing: {len(esiti) - len(persi)}"
        f" · senza codice: {len(persi)}")
    for (noc, nome), motivo in sorted(persi.items()):
        log(f"    {noc} {nome}: {motivo}")
    return True


# ====================================================================== NOTION
class ErroreServer(RuntimeError):
    """Notion non ha risposto bene a una scrittura: non si sa se la riga è stata creata."""


def notion(metodo, percorso, **kwargs):
    """Chiamata all'API di Notion; riprova se Notion è occupato (429) o in errore (5xx).
    Una scrittura finita in errore 5xx NON si ripete qui: la riga potrebbe esserci già (vedi crea_riga)."""
    scrittura = percorso == "/pages"
    r = None
    for tentativo in range(5):
        r = requests.request(metodo, "https://api.notion.com/v1" + percorso,
                             headers=NOTION_HEADERS, timeout=60, **kwargs)
        if r.status_code >= 500 and scrittura:
            raise ErroreServer(f"Notion ha risposto {r.status_code}")
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(float(r.headers.get("Retry-After", 2)) + tentativo)
            continue
        break
    if r.status_code == 404:
        raise RuntimeError("Notion non trova il database: aprilo, ••• → Connessioni, "
                           "aggiungi la connessione «Agente Squash».")
    if not r.ok:
        raise RuntimeError(f"Notion ha risposto {r.status_code}: {r.text[:400]}")
    return r.json()


def controlla_colonne():
    """Si ferma se nel database manca una colonna con il nome esatto della scheda 87."""
    props = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    mancanti = [c for c in COLONNE.values() if c not in props]
    if mancanti:
        sys.exit("ERRORE: nel database non trovo le colonne: " + ", ".join(mancanti)
                 + ". Colonne presenti: " + ", ".join(props))


LIMITE_NOTION = 10000   # una ricerca dell'API restituisce al massimo 10.000 righe (regola 11 del README)


def mesi(inizio, fine):
    """Coppie (primo giorno del mese, primo giorno del mese dopo) da «inizio» a «fine»."""
    anno, mese = int(inizio[:4]), int(inizio[5:7])
    while f"{anno}-{mese:02d}" <= fine[:7]:
        dopo = (anno + mese // 12, mese % 12 + 1)
        yield f"{anno}-{mese:02d}-01", f"{dopo[0]}-{dopo[1]:02d}-01"
        anno, mese = dopo


def testo_di(props, chiave):
    """Testo di una colonna di una riga letta da Notion."""
    parti = (props.get(COLONNE[chiave]) or {}).get("rich_text") or []
    return "".join(x.get("plain_text", "") for x in parti)


def righe_notion(filtro, ordine):
    """Tutte le righe di una ricerca, una alla volta. L'ordine fisso serve: senza, Notion può
    rimescolare le righe tra una pagina e l'altra (scheda 61 §12). Salta le righe nel cestino."""
    n, cursore = 0, None
    while True:
        corpo = {"page_size": 100, "filter": filtro, "sorts": [ordine]}
        if cursore:
            corpo["start_cursor"] = cursore
        dati = notion("POST", f"/databases/{DATABASE_ID}/query", json=corpo)
        for pagina in dati["results"]:
            n += 1
            if not (pagina.get("archived") or pagina.get("in_trash")):
                yield pagina["properties"]
        if not dati.get("has_more"):
            break
        cursore = dati["next_cursor"]
    if n >= LIMITE_NOTION:
        sys.exit(f"ERRORE: una lettura ha {n} righe, il limite di Notion. Va divisa ancora.")


PER_ID = {"property": COLONNE["uid"], "direction": "ascending"}
PER_CREAZIONE = {"timestamp": "created_time", "direction": "ascending"}


def gia_in_notion():
    """«ID univoco» delle righe già scritte. Legge un mese e un genere alla volta (così nessuna lettura
    supera le 10.000 righe) e ogni blocco DUE volte, in due ordini diversi, unendo le letture: Notion a
    volte nasconde qualche riga, e quali dipende dall'ordine (README, regola 12)."""
    ids = set()
    for da, a in mesi(DATA_INIZIO, date.today().isoformat()):
        for gender in GENERI:
            filtro = {"and": [{"property": COLONNE["data"], "date": {"on_or_after": da}},
                              {"property": COLONNE["data"], "date": {"before": a}},
                              {"property": COLONNE["gender"], "select": {"equals": gender}}]}
            for ordine in (PER_ID, PER_CREAZIONE):
                ids.update(testo_di(props, "uid") for props in righe_notion(filtro, ordine))
    ids.discard("")
    return ids


def rileggi_gara(prefisso):
    """«ID univoco» delle righe di UNA gara (stesso inizio dell'ID): ultimo controllo prima di scrivere."""
    filtro = {"property": COLONNE["uid"], "rich_text": {"starts_with": prefisso}}
    return {testo_di(props, "uid") for props in righe_notion(filtro, PER_CREAZIONE)}


def gara_di(r):
    """Inizio dell'ID univoco, uguale per tutte le barche della stessa gara."""
    return r["ID univoco"].rsplit("|", 1)[0] + "|"


def testo(v):
    return {"rich_text": [{"text": {"content": str(v)[:2000]}}] if v else []}


def scelta(v):
    return {"select": {"name": str(v).replace(",", " ")[:100]} if v else None}


def numero(v):
    return {"number": v}


def crea_riga(r):
    """Scrive una riga nuova (non modifica e non cancella mai righe esistenti)."""
    props = {COLONNE["titolo"]: {"title": [{"text": {"content": r["Riga"][:2000]}}]},
             COLONNE["data"]: {"date": {"start": r["Data"]}}, COLONNE["fonte"]: {"url": r["Fonte"]}}
    for chiave in ("equipaggio", "noc", "barca", "idwr", "tempo", "uid"):
        props[COLONNE[chiave]] = testo(r[COLONNE[chiave]])
    for chiave in ("gender", "disciplina", "specialita", "turno", "stato", "torneo", "livello"):
        props[COLONNE[chiave]] = scelta(r[COLONNE[chiave]])
    for chiave in ("batteria", "posizione", "partenti", "finale"):
        props[COLONNE[chiave]] = numero(r[COLONNE[chiave]])
    for tentativo in range(1, 5):
        try:
            notion("POST", "/pages", json={"parent": {"database_id": DATABASE_ID}, "properties": props})
            return
        except (ErroreServer, requests.ConnectionError, requests.Timeout) as e:
            time.sleep(5 * tentativo)
            filtro = {"property": COLONNE["uid"], "rich_text": {"equals": r["ID univoco"]}}
            if any(True for _ in righe_notion(filtro, PER_CREAZIONE)):
                return                                         # era stata scritta lo stesso
            if tentativo == 4:
                raise RuntimeError(f"riga non scritta dopo 4 tentativi: {e}") from e


# ====================================================================== GIRO COMPLETO
COLONNE_CSV = ["ID univoco", "Torneo", "Livello", "Data", "Gender", "Disciplina", "Specialità", "Turno",
               "Batteria", "Posizione", "Stato", "NOC", "Barca", "Equipaggio", "ID WR", "Tempo", "Partenti",
               "Piazzamento finale", "Fonte", "Esito"]


def main():
    log(f"Agente Rowing {VERSIONE} · {datetime.now(timezone.utc):%d/%m/%Y %H:%M} UTC · "
        f"{'PROVA (non scrive su Notion)' if DRY_RUN else 'LANCIO VERO'} · dal {DATA_INIZIO} · turni: {TURNI}"
        + (f" · solo gara «{SOLO_GARA}»" if SOLO_GARA else ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", DATA_INIZIO):
        sys.exit(f"ERRORE: DATA_INIZIO deve essere AAAA-MM-GG (ho ricevuto «{DATA_INIZIO}»).")
    if TURNI not in ("tutti", "finali"):
        sys.exit(f"ERRORE: TURNI deve essere tutti o finali (ho ricevuto «{TURNI}»).")

    # 1. Notion: controllo delle colonne e lettura delle righe già scritte
    ids = set()
    if NOTION_TOKEN and DATABASE_ID:
        controlla_colonne()
        ids = gia_in_notion()
        log(f"Righe già in Notion: {len(ids):,}")
    elif not DRY_RUN:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    else:
        log("Notion non letto (prova senza Secrets): tutte le righe risultano nuove.")

    # 2. Elenco delle gare
    extra = [r for r in leggi_integrazioni() if r["Data"] >= DATA_INIZIO
             and (not SOLO_GARA or SOLO_GARA.lower() in r["Torneo"].lower() or SOLO_GARA == codice_gara(r["ID univoco"]))
             and (TURNI == "tutti" or r["Turno"].startswith("Final "))]
    da_csv = {codice_gara(r["ID univoco"]) for r in extra}
    log(f"  {len(da_csv)} gare trascritte dai PDF, {len(extra)} righe")
    gare, da_pdf = elenco_gare(da_csv)
    if not gare:
        log("Nessuna gara scelta: controlla DATA_INIZIO e SOLO_GARA.")

    # 3. Lettura dei risultati e scrittura delle righe nuove
    tutte, visti, scritte, errori_notion, fermato = [], Counter(), 0, 0, False
    pieno, ritrovate, abbinati = bool(ids), 0, None
    # Dopo le gare del sito vengono quelle dei PDF: servono i codici degli atleti già letti
    for c in gare + [{"csv": k} for k in dict.fromkeys(codice_gara(r["ID univoco"]) for r in extra)]:
        if minuti() > TEMPO_MAX_MINUTI:
            log(f"\n⏱ Limite di {TEMPO_MAX_MINUTI:.0f} minuti: mi fermo, il prossimo lancio riprende da qui.")
            fermato = True
            break
        if "csv" in c:
            if abbinati is None:
                log("\n--- Gare dai PDF ufficiali ---")
                abbinati = abbina_atleti(extra, {k for r in tutte for k in r["ID WR"].split(",") if k})
            if not abbinati:
                errori_sito.append("archivio atleti non letto: gare dei PDF non scritte, riprova più tardi")
                break
            righe, note = [r for r in extra if codice_gara(r["ID univoco"]) == c["csv"]], []
            nome, fine = righe[0]["Torneo"], max(r["Data"] for r in righe)
        else:
            righe, note = leggi_gara(c)
            nome, fine = nome_torneo(c), c["EndDate"][:10]
        if not righe:
            errori_sito.append(f"{nome}: il sito la segna con risultati, ma non ho trovato righe")
        # Prima di scrivere rileggo da Notion le gare che hanno righe «nuove» (inutile se il db era vuoto)
        if pieno and not DRY_RUN:
            for prefisso in {gara_di(r) for r in righe if r["ID univoco"] not in ids}:
                trovati = rileggi_gara(prefisso) - ids
                ritrovate += len(trovati)
                ids |= trovati
        # Gara già in Notion a cui manca qualche barca: di solito è Notion che la nasconde. Non scrivo e
        # segnalo. Se invece un lancio si è interrotto a metà gara: SCRIVI_MANCANTI = true.
        gia_presenti = {gara_di(r) for r in righe if r["ID univoco"] in ids}
        for r in righe:
            uid = r["ID univoco"]
            visti[uid] += 1
            if visti[uid] > 1:
                r["Esito"] = "ripetuta nel lancio (non scritta)"
            elif uid in ids:
                r["Esito"] = "già in Notion"
            elif gara_di(r) in gia_presenti and not SCRIVI_MANCANTI:
                r["Esito"] = "da controllare (non scritta)"
                note.append(f"{r['Riga']}: manca in Notion ma la sua gara c'è già: non scritta, da controllare")
            else:
                r["Esito"] = "nuova"
                if not DRY_RUN:
                    try:
                        crea_riga(r)
                        scritte += 1
                        r["Esito"] = "scritta"
                        time.sleep(PAUSA_NOTION)
                    except (RuntimeError, requests.RequestException) as e:
                        errori_notion += 1
                        r["Esito"] = f"ERRORE: {e}"[:200]
                        log(f"      Errore Notion: {e}")
        tutte.extend(righe)
        log(f"\n· {fine} {nome} [{c.get('csv') or c['CompetitionCode']}] · gare {len({gara_di(r) for r in righe})}"
            f" · righe {len(righe)}, nuove {sum(r['Esito'] in ('nuova', 'scritta') for r in righe)}")
        for specialita in dict.fromkeys(r["Specialità"] for r in righe):       # podio di ogni specialità
            podio = sorted((r for r in righe if r["Specialità"] == specialita and r["Turno"] == "Final A"
                            and r["Posizione"] and r["Posizione"] <= 3), key=lambda r: r["Posizione"])
            log(f"    {specialita}: " + (", ".join(f"{r['Barca']} {r['Tempo']}" for r in podio) or "nessuna finale A"))
        for n in note:
            log(f"    nota: {n}")

    # 4. Rapporto
    with open(CARTELLA / "prova_rowing.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLONNE_CSV, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(tutte)

    def conta(chiave):
        return " · ".join(f"{k} {v:,}" for k, v in Counter(r[chiave] for r in tutte if r[chiave]).most_common())

    log("\n" + "=" * 70)
    log(f"Competizioni lette: {len({codice_gara(r['ID univoco']) for r in tutte})} · gare: {len({gara_di(r) for r in tutte}):,} · righe: {len(tutte):,}"
        f" · atleti diversi: {len({k for r in tutte for k in r['ID WR'].split(',') if k}):,}"
        f" · nuove: {sum(r['Esito'] in ('nuova', 'scritta') for r in tutte):,} · scritte: {scritte:,}"
        f" · errori Notion: {errori_notion}")
    for chiave in ("Livello", "Gender", "Disciplina", "Specialità", "Turno"):
        log(f"Per {chiave.lower()}: {conta(chiave)}")
    log(f"Righe con Posizione 1: {sum(r['Posizione'] == 1 for r in tutte):,} (nelle gare del sito: una per gara)")
    log(f"Stati: {conta('Stato') or 'nessuno'}")
    stati_nuovi = sorted({r["Stato"] for r in tutte if r["Stato"]} - STATI_NOTI)
    if stati_nuovi:
        log(f"  ⚠ stati mai visti prima: {', '.join(stati_nuovi)} (Notion crea l'opzione da solo)")
    log(f"Righe senza NOC: {sum(not r['NOC'] for r in tutte)} · senza equipaggio: {sum(not r['Equipaggio'] for r in tutte)}"
        f" · con Piazzamento finale: {sum(bool(r['Piazzamento finale']) for r in tutte):,}")
    log(f"ID univoci ripetuti nel lancio: {sum(v > 1 for v in visti.values())} (deve essere 0)")
    log(f"Righe da controllare a mano (gara già in Notion, non scritte): "
        f"{sum(r['Esito'].startswith('da controllare') for r in tutte)}")
    log(f"Righe che Notion aveva nascosto, ritrovate al controllo prima di scrivere: {ritrovate}")
    italiane = [r for r in tutte if r["NOC"] == "ITA"]
    log(f"Italia: {len(italiane)} righe, {len({k for r in italiane for k in r['ID WR'].split(',') if k})} atleti · podi:")
    for r in sorted((r for r in italiane if r["Turno"] == "Final A" and r["Posizione"] and r["Posizione"] <= 3),
                    key=lambda r: (r["Posizione"], r["Data"])):
        log(f"  {r['Posizione']} · {r['Specialità']} · {r['Equipaggio']} · {r['Torneo']}")
    if da_pdf:
        log(f"\nGare importanti ancora senza dati ({len(da_pdf)}): fonte da trovare (scheda 87 §3.2)")
        for c in da_pdf:
            log(f"  - {c['StartDate'][:10]} {nome_torneo(c)} · {pagina_evento(c)}")
    log(f"\nRichieste a World Rowing: {richieste_fatte} · errori del sito: {len(errori_sito)}")
    for e in errori_sito[:20]:
        log(f"  ✗ {e}")
    log(f"Durata: {minuti():.1f} minuti" + (" (fermato per il limite di tempo)" if fermato else ""))


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):      # errore spiegato a parole: lo metto anche nel rapporto
            log(e.code)
            e.code = 1
        raise
    finally:
        (CARTELLA / "rapporto_rowing.txt").write_text("\n".join(righe_rapporto) + "\n", encoding="utf-8")
    # lancio «rosso» su GitHub se c'è qualcosa da guardare nel rapporto
    if errori_sito or any("Errore Notion" in r for r in righe_rapporto):
        sys.exit(1)
