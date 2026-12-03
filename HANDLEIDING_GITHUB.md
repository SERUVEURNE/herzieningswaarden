# Indices online zetten via GitHub (eenmalig, ±15 minuten)

Resultaat: een vaste link zoals `https://<jouw-naam>.github.io/indices/` die iedereen kan openen.
Begin van elke maand haalt GitHub automatisch de nieuwe indices op en werkt de pagina bij.

## 1. Account en repository
1. Maak een gratis account op https://github.com (bv. met je bedrijfsmail). Kies een korte naam,
   bv. de naam van je bedrijf: die komt in de link.
2. Klik rechtsboven op **+ → New repository**.
   - Naam: `indices`
   - Zichtbaarheid: **Public** (nodig voor de gratis website; het gaat om openbare overheidscijfers)
   - Vink niets anders aan → **Create repository**.

## 2. Bestanden uploaden
1. Klik op de pagina van de nieuwe repository op **uploading an existing file**.
2. Pak de zip uit en sleep **de inhoud** van de map (niet de map zelf) in het venster,
   inclusief de map `.github`.
   *Zie je `.github` niet? Toon verborgen bestanden: Windows Verkenner → Beeld → Verborgen items.*
3. Klik **Commit changes**.

## 3. Website en rechten aanzetten
1. **Settings → Pages** → bij *Source* kies **GitHub Actions**.
2. **Settings → Actions → General** → onderaan *Workflow permissions* → **Read and write permissions** → Save.

## 4. Eerste keer starten
1. Tab **Actions** → links **Indices ophalen en publiceren** → **Run workflow** → **Run workflow**.
2. Na 1 à 2 minuten staat er een groen vinkje. Klik erop: bovenaan staat de link naar je website.
3. Deel die link met je collega's.

## Daarna
- **Automatisch:** op dag 1, 2, 3, 5 en 10 van elke maand (09:00).
- **Mislukt een run?** GitHub stuurt je een mail. Klik op de rode run om het logboek te zien.
- **Waarde handmatig invullen:** open `handmatig.csv` op GitHub → potloodje → regel toevoegen
  (bv. `k1;2026-11;123,45`) → Commit. De website wordt binnen 2 minuten bijgewerkt.
- **Index toevoegen of regel aanpassen:** idem in `config.json`.
