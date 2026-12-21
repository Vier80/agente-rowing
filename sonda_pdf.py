#!/usr/bin/env python3
"""Sonda PDF del canottaggio (scheda 87) · versione 0.1 (21/12/2026)

Scarica da worldrowing.com i PDF ufficiali delle gare che il servizio dati non ha (continentali e
Giochi del Mediterraneo) e li mette nella cartella «pdf», divisi per gara. NON tocca Notion.
Serve una volta sola: con questi file Claude prepara «integrazioni_rowing.csv» per l'agente 0.2.
"""
import sys
import time
from pathlib import Path

import requests

BASE = "https://worldrowing.com/wp-content/uploads/"
PAUSA = 1.0                                   # secondi tra un file e l'altro (cortesia)

# cartella -> PDF (indirizzi letti nelle pagine evento il 21/12/2026)
PDF = {
    "2025_sudamericani": [
        "2025/12/SACHps-Asuncion-2025-RESULTADOS-DE-CARRERAS-PRIMERA-JORNADA-MARTES-25-v260325-9hs.pdf",
        "2025/12/SACHps-Asuncion-2025-RESULTADO-DE-CARRERAS-SEGUNDA-JORNADA-MIERCOLES-26-v260325.pdf"],
    "2025_americhe_beach": [
        "2025/06/2025-CRC-Americas-Beach-Sprint-Chps-CM1X-results.pdf",
        "2025/06/2025-CRC-Americas-Beach-Sprint-Chps-CW1X-results.pdf",
        "2025/09/2025-CRC-Americas-Beach-Sprint-Chps-CMiX2x-results.pdf"],
    "2025_asia_beach_agosto": ["2025/09/result-summary-AsiaRowingBSCHs.pdf"],
    "2025_asia_beach_finals": [
        "2025/09/Results-Summary-by-Event-CM1X.pdf", "2025/09/Results-Summary-by-Event-CW1x.pdf",
        "2025/09/Results-Summary-by-Event-CMix2x.pdf"],
    "2025_europei_beach": [
        "2024/11/2025-ERBSC-FinalRanking.pdf", "2024/11/2025-ERBSC-Knockouts-Saturday-11-October.pdf",
        "2024/11/2025-ERBSC-Knockouts-Sunday-12-October.pdf", "2024/11/2025-ERBSC-Last-8-Sunday-12-October.pdf",
        "2024/11/2025-ER-Beach-Sprints-Summary_Detailed-Entry-list.pdf"],
    "2025_asiatici": [
        "2025/10/Heat_results__20251016358.pdf", "2025/10/results-for-17__20251017882.pdf",
        "2025/10/results-for-18-20251018111530.pdf", "2025/10/results-for-19__20251019475.pdf"],
    "2025_africa_beach": [
        "2025/10/CM1x-TT.pdf", "2025/10/CM1x-Reps.pdf", "2025/10/CM1xQF.pdf", "2025/11/CM1x-SF1.pdf",
        "2025/11/CM1x-SF2.pdf", "2025/11/CM1x-FB.pdf", "2025/11/CM1x-FA.pdf",
        "2025/10/CW1x-TT.pdf", "2025/10/CW1x-Reps.pdf", "2025/11/CW1x-SF1.pdf", "2025/11/CW1x-FB.pdf",
        "2025/11/CW1x-FA.pdf",
        "2025/10/CMix2x-TT.pdf", "2025/10/CMix2x-Reps.pdf", "2025/11/CMix2x-SF1.pdf", "2025/11/CMix2x-SF2.pdf",
        "2025/11/CMix2x-FB.pdf", "2025/11/CMix2x-FA.pdf"],
    "2025_africani": ["2025/11/2025_African_Rowing_Championships_Final_Results1.pdf"],
    "2026_asia_beach": ["2026/08/Results-Booklet_2026-ARBSC.pdf"],
    "2026_mediterraneo": [
        "2026/09/Taranto2026_ROW_EntryListbyNOC.pdf", "2026/09/Taranto2026_ROW_Medallists_Event.pdf",
        "2026/09/Taranto2026_ROW_Results_M1x.pdf", "2026/09/Taranto2026_ROW_Results_W1x.pdf",
        "2026/09/Taranto2026_ROW_Results_M2x.pdf", "2026/09/Taranto2026_ROW_Results_W2x.pdf"],
    "2026_europei_beach": [
        "2026/05/Detailed-Beach-Sprint-Entry-List.pdf",
        "2026/05/RESULTS-M1x-TT1.pdf", "2026/05/RESULTS-M1x-TT2-1.pdf", "2026/05/RESULTS-M1x-KNOCKOUTS.pdf",
        "2026/05/RESULTS-M1x-QF-1.pdf",
        "2026/05/RESULTS-W1x-TT1.pdf", "2026/05/RESULTS-W1x-TT2.pdf", "2026/05/RESULTS-W1x-KNOCKOUTS.pdf",
        "2026/05/RESULTS-W1x-QF.pdf",
        "2026/05/RESULTS-Mix2x-TT1.pdf", "2026/05/RESULTS-Mix2x-TT2.pdf", "2026/05/RESULTS-Mix2x-KNOCKOUTS.pdf",
        "2026/05/RESULTS-Mix2x-QF.pdf", "2026/05/MEDAL-TABLE.pdf"],
    "2026_africani": ["2026/09/Summary-Results_2026-AFRICAN-ROWING-CHAMPIONSHIPS-Medals-Table.pdf"],
}


def main():
    sessione = requests.Session()
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    sessione.headers["User-Agent"] = "agente-rowing-LA28/sonda (+https://github.com/vier80/agente-rowing)"
    presi, mancanti = 0, []
    for cartella, elenco in PDF.items():
        dove = Path("pdf") / cartella
        dove.mkdir(parents=True, exist_ok=True)
        for percorso in elenco:
            try:
                r = sessione.get(BASE + percorso, timeout=60)
                # un PDF vero comincia sempre con «%PDF»: così scarto le pagine di errore
                if r.status_code == 200 and r.content[:4] == b"%PDF":
                    (dove / percorso.rsplit("/", 1)[-1]).write_bytes(r.content)
                    presi += 1
                    print(f"ok  {cartella}/{percorso.rsplit('/', 1)[-1]} ({len(r.content) // 1024} KB)", flush=True)
                else:
                    mancanti.append(f"{percorso}: HTTP {r.status_code}, non è un PDF")
            except requests.RequestException as e:
                mancanti.append(f"{percorso}: {type(e).__name__}")
            time.sleep(PAUSA)
    print(f"\nPDF scaricati: {presi} su {sum(map(len, PDF.values()))}")
    for m in mancanti:
        print("  ✗", m)
    if not presi:
        sys.exit("ERRORE: nessun PDF scaricato, il sito non risponde ai server di GitHub.")


if __name__ == "__main__":
    main()
