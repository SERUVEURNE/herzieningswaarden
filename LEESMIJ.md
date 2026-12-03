# Indices-agent en overzichtsplatform

Haalt elke maand de herzieningsindexen op uit de bronnen in je Excel (FOD Economie, Statbel)
en zet ze samen op één platform: **dashboard.html**.

## Installatie (eenmalig, Windows)
1. Installeer Python 3.10 of nieuwer (python.org; vink “Add Python to PATH” aan).
2. Open een opdrachtprompt in deze map en voer uit:
   `pip install -r requirements.txt`
3. Dubbelklik **run_agent.bat**. De agent haalt alles op en opent daarna het dashboard.
4. Dubbelklik **installeer_maandtaak.bat**. Windows draait de agent dan automatisch op dag 1, 2, 3, 5 en 10
   van elke maand om 10:00. Meerdere runs zijn veilig: een publicatie die later komt of een herziene waarde
   wordt zo toch opgepikt.

## Wat je krijgt
| Bestand | Inhoud |
|---|---|
| `dashboard.html` | Het platform: laatste waarden, grafiek, herzieningsberekening, historiek, logboek |
| `Indices_historiek.xlsx` | Alle maanden × alle indices, om te gebruiken in je eigen Excel (VERT.ZOEKEN/XLOOKUP) |
| `data/indices.json` | De database met de volledige historiek (wordt nooit gewist; herzieningen worden gelogd) |
| `data/agent.log` | Logboek van elke run |

## Indices en regels (aanpasbaar in config.json)
| Code | Bron | Regel VS / aanbesteding |
|---|---|---|
| s | FOD Economie | maand zelf / maand zelf |
| i (Index I-2021) en i+ (Index I+) | FOD Economie (Indice I-2021, blad Nl) | maand ervoor / maand ervoor |
| k1, k2, OW101, OW131, OW549, OW549ter, OW550bis | FOD Economie | maand ervoor / maand ervoor |
| t0, t1, t2 | FOD Economie | maand ervoor / maand ervoor |
| ic, ig | Statbel CPI | maand ervoor / maand ervoor |
| nace0020, nace2800, nace2030 | Statbel PRESS_OPI08, blad “binnenlandse markt” | 3 maanden ervoor / maand ervoor |

De regels zijn overgenomen uit je Excel (“waarde van de maand voor VS”, “waarde van 3 maand voor VS”, enz.)
en uit je formuleblad (s = datum uitvoering, i = maand vóór uitvoering).
Controleer ze: gewoon `offset_vs` en `offset_aanbesteding` aanpassen in config.json.

## Als een index niet gevonden wordt
- Draai `run_agent.bat --diagnose`. In `data/diagnose.txt` staat dan wat in elk gedownload bestand zit.
  Pas daarmee de `label_regex` van die index in config.json aan.
- Of vul de waarde handmatig in **handmatig.csv** (`code;maand;waarde`, bv. `k1;2026-11;123,45`)
  en draai `run_agent.bat --alleen-dashboard`. Handmatige waarden hebben altijd voorrang.

## Mac / Linux
`pip3 install -r requirements.txt` en plan via cron: `0 10 1,2,3,5,10 * * cd /pad/naar/map && python3 indices_agent.py`

## Online zetten via GitHub (voor iedereen, zonder pc)
Zie **HANDLEIDING_GITHUB.md**. Daarna draait de agent automatisch in de cloud en heeft iedereen
één vaste link naar het dashboard (incl. Excel-download).
