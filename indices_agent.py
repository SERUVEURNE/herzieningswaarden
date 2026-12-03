#!/usr/bin/env python3
"""
Indices-agent
-------------
Haalt maandelijks de herzieningsindexen op (FOD Economie, Statbel), bewaart de
volledige historiek en bouwt één overzichtsplatform (dashboard.html) +
een Excel-export (Indices_historiek.xlsx).

Gebruik:
    python indices_agent.py              # ophalen + dashboard bijwerken
    python indices_agent.py --diagnose   # tonen wat in elk bronbestand staat
    python indices_agent.py --alleen-dashboard
"""
import argparse, csv, datetime as dt, io, json, re, sys, traceback, zipfile
from pathlib import Path
from urllib.parse import urljoin, urlparse, parse_qs, unquote

BASIS = Path(__file__).resolve().parent
DATA = BASIS / "data"
DOWNLOADS = DATA / "downloads"
DB = DATA / "indices.json"
HANDMATIG = BASIS / "handmatig.csv"
LOG = DATA / "agent.log"
META_SLEUTELS = ("naam", "bron", "offset_vs", "offset_aanbesteding", "bron_url", "aanbesteding_vanaf_dag")
UA = {"User-Agent": "Mozilla/5.0 (indices-agent; maandelijkse prijsherziening)"}

MAANDEN = {
    # nl
    "jan": 1, "januari": 1, "feb": 2, "februari": 2, "maa": 3, "mrt": 3, "maart": 3, "apr": 4, "april": 4,
    "mei": 5, "jun": 6, "juni": 6, "jul": 7, "juli": 7, "aug": 8, "augustus": 8, "sep": 9, "sept": 9,
    "september": 9, "okt": 10, "oktober": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
    # fr
    "janv": 1, "janvier": 1, "févr": 2, "fevr": 2, "février": 2, "fevrier": 2, "mars": 3, "avr": 4, "avril": 4,
    "mai": 5, "juin": 6, "juil": 7, "juillet": 7, "août": 8, "aout": 8, "oct": 10, "octobre": 10,
    "déc": 12, "décembre": 12, "decembre": 12, "septembre": 9, "novembre": 11,
    # en
    "january": 1, "february": 2, "march": 3, "mar": 3, "may": 5, "june": 6, "july": 7, "august": 8,
    "october": 10,
}


def log(msg):
    regel = f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}  {msg}"
    print(regel)
    DATA.mkdir(exist_ok=True)
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(regel + "\n")


# ---------------------------------------------------------------- datums
def maand_van(v, vorig_jaar=None):
    """Probeer een cel om te zetten naar 'YYYY-MM'. Geeft None als dat niet lukt."""
    if v is None:
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, (int, float)):
        f = float(v)
        if 30000 < f < 60000 and f == int(f):  # Excel-serienummer
            d = dt.date(1899, 12, 30) + dt.timedelta(days=int(f))
            return f"{d.year:04d}-{d.month:02d}"
        return None
    s = str(v).strip().lower().replace(" ", " ")
    if not s or len(s) > 30:
        return None
    m = re.fullmatch(r"(\d{4})\s*[-/.m ]\s*(\d{1,2})(\s*[-/.]\s*\d{1,2})?( 00:00:00)?", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    m = re.fullmatch(r"(\d{1,2}\s*[-/.]\s*)?(\d{1,2})\s*[-/.]\s*(\d{4})", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{int(m.group(3)):04d}-{int(m.group(2)):02d}"
    m = re.fullmatch(r"([a-zéûè]+)\.?\s*[-/ ]?\s*'?(\d{2}|\d{4})", s)
    if m and m.group(1) in MAANDEN:
        j = int(m.group(2)); j = j + 2000 if j < 100 else j
        return f"{j:04d}-{MAANDEN[m.group(1)]:02d}"
    m = re.fullmatch(r"(\d{4})\s*[-/ ]?\s*([a-zéûè]+)\.?", s)
    if m and m.group(2) in MAANDEN:
        return f"{int(m.group(1)):04d}-{MAANDEN[m.group(2)]:02d}"
    if vorig_jaar and s.rstrip(".") in MAANDEN:
        return f"{vorig_jaar:04d}-{MAANDEN[s.rstrip('.')]:02d}"
    return None


def alleen_maandnaam(v):
    if isinstance(v, str):
        s = v.strip().lower().rstrip(".")
        return MAANDEN.get(s)
    return None


def jaar(v):
    if isinstance(v, (int, float)) and float(v) == int(v) and 1950 <= int(v) <= 2100:
        return int(v)
    if isinstance(v, str) and re.fullmatch(r"\s*(19|20)\d\d\s*", v):
        return int(v)
    return None


def getal(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "").replace(" ", "")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})*,\d+", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d+,\d+", s):
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def maand_plus(ym, n):
    j, m = map(int, ym.split("-"))
    t = j * 12 + (m - 1) + n
    return f"{t // 12:04d}-{t % 12 + 1:02d}"


# ---------------------------------------------------------------- bestanden lezen
def lees_tabellen(pad: Path):
    """Geeft [(bladnaam, grid)] terug; grid = lijst van rijen met celwaarden."""
    suf = pad.suffix.lower()
    if suf == ".zip":
        out = []
        with zipfile.ZipFile(pad) as z:
            for n in z.namelist():
                if re.search(r"\.(xlsx|xls|csv|txt)$", n, re.I):
                    tmp = pad.parent / (pad.stem + "__" + Path(n).name)
                    tmp.write_bytes(z.read(n))
                    out += [(f"{Path(n).name}:{b}", g) for b, g in lees_tabellen(tmp)]
        return out
    if suf in (".xlsx", ".xlsm"):
        import openpyxl
        try:
            wb = openpyxl.load_workbook(pad, data_only=True, read_only=True)
            out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
        except Exception:
            out = []
        if not out or max(len(g) for _, g in out) <= 2:  # beschadigd of foute afmetingen: ruw lezen
            ruw = lees_xlsx_ruw(pad)
            if ruw and max(len(g) for _, g in ruw) > max([len(g) for _, g in out] + [0]):
                return ruw
        return out
    if suf == ".xls":
        import xlrd
        wb = xlrd.open_workbook(pad)
        out = []
        for sh in wb.sheets():
            grid = []
            for r in range(sh.nrows):
                rij = []
                for c in range(sh.ncols):
                    cel = sh.cell(r, c)
                    if cel.ctype == xlrd.XL_CELL_DATE:
                        rij.append(xlrd.xldate.xldate_as_datetime(cel.value, wb.datemode))
                    else:
                        rij.append(cel.value if cel.value != "" else None)
                grid.append(rij)
            out.append((sh.name, grid))
        return out
    if suf in (".csv", ".txt"):
        raw = pad.read_bytes()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                tekst = raw.decode(enc); break
            except UnicodeDecodeError:
                continue
        try:
            dialect = csv.Sniffer().sniff(tekst[:5000], delimiters=";,\t|")
        except csv.Error:
            dialect = csv.excel
        return [("csv", [[c if c != "" else None for c in r] for r in csv.reader(io.StringIO(tekst), dialect)])]
    return []


def lees_xlsx_ruw(pad):
    """Leest een .xlsx rechtstreeks uit de XML (voor bestanden die openpyxl niet aankan)."""
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    with zipfile.ZipFile(pad) as z:
        namen = set(z.namelist())
        gedeeld = []
        if "xl/sharedStrings.xml" in namen:
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", ns):
                gedeeld.append("".join(t.text or "" for t in si.iter("{%s}t" % ns["m"])))
        rels = {rel.get("Id"): rel.get("Target") for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        out = []
        for sh in ET.fromstring(z.read("xl/workbook.xml")).find("m:sheets", ns):
            doel = rels.get(sh.get("{%s}id" % ns["r"]), "")
            doel = doel.lstrip("/") if doel.startswith("/") else "xl/" + doel
            if doel not in namen:
                continue
            grid = {}
            for c in ET.fromstring(z.read(doel)).iter("{%s}c" % ns["m"]):
                ref = c.get("r"); m = re.match(r"([A-Z]+)(\d+)", ref or "")
                if not m:
                    continue
                kol = 0
                for ch in m.group(1):
                    kol = kol * 26 + ord(ch) - 64
                v = c.find("m:v", ns); t = c.get("t")
                if t == "s" and v is not None:
                    val = gedeeld[int(v.text)]
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter("{%s}t" % ns["m"]))
                elif v is not None and v.text is not None:
                    val = v.text if t in ("str", "e") else (float(v.text) if re.fullmatch(r"-?[\d.]+(E-?\d+)?", v.text) else v.text)
                else:
                    continue
                grid.setdefault(int(m.group(2)) - 1, {})[kol - 1] = val
            if grid:
                nr, nc = max(grid) + 1, max(max(r) for r in grid.values()) + 1
                out.append((sh.get("name"), [[grid.get(i, {}).get(j) for j in range(nc)] for i in range(nr)]))
            else:
                out.append((sh.get("name"), []))
        return out


# ---------------------------------------------------------------- PDF's (FOD Economie: s/S en T0-T5)
def pdf_tekst(pad):
    import pypdf
    t = " ".join((pg.extract_text() or "") for pg in pypdf.PdfReader(str(pad)).pages)
    t = re.sub(r"\s+", " ", t)
    return re.sub(r"(\d{1,2})/ ?(\d{2})/ ?(\d{4})", r"\1/\2/\3", t)


def reeks_pdf_T(tekst, kolom):
    """Tabel 'Parameters T0 tot T5 met S-waarde A20': datum gevolgd door 6 waarden."""
    reeks = {}
    for m in re.finditer(r"\b\d{1,2}/(\d{2})/(\d{4})\*?\s+((?:[\d.]+,\d+\s+){5}[\d.]+,\d+)", tekst):
        waarden = m.group(3).split()
        reeks[f"{m.group(2)}-{m.group(1)}"] = getal(waarden[kolom])
    return reeks


def reeks_pdf_s(tekst, grootte="c", categorie="A", offerte_vanaf="11/06/2007"):
    """Omzendbrieven 'Waarden S en s': waarde 'gemiddeld loon + sociale lasten' per periode,
    voor de gekozen grootte van werkgever (a/b/c) en categorie (A-D). Elke maand van de periode krijgt de waarde."""
    perioden = {van: tot for van, tot in re.findall(
        r"sociale lasten van (\d{2}/\d{2}/\d{4}) tot (\d{2}/\d{2}/\d{4})", tekst)}
    starts = list(re.finditer(r'Waarden kleine "?s"? op (\d{2}/\d{2}/\d{4}) voor de offerten neergelegd vanaf '
                              + re.escape(offerte_vanaf), tekst))
    kol = "ABCD".index(categorie.upper())
    reeks = {}
    for k, m in enumerate(starts):
        einde = tekst.find('Waarden kleine', m.end())
        deel = tekst[m.end(): einde if einde > 0 else len(tekst)]
        g = re.search(re.escape(grootte) + r"\) voor werkgevers", deel)
        if not g:
            continue
        w = re.search(r"s op\s+([\d.]+,\d+)\s+([\d.]+,\d+)\s+([\d.]+,\d+)\s+([\d.]+,\d+)", deel[g.end():])
        if not w:
            continue
        waarde = getal(w.group(kol + 1))
        d, mnd, jr = m.group(1).split("/")
        van = f"{jr}-{mnd}"
        tot = perioden.get(m.group(1))
        tot = f"{tot[6:10]}-{tot[3:5]}" if tot else van
        maand = van
        while maand <= tot:
            reeks[maand] = waarde
            maand = maand_plus(maand, 1)
    return reeks


# ---------------------------------------------------------------- reeksen zoeken
def reeks_in_rij(grid, r, c):
    """Index staat als rijlabel; maanden staan als kolomkoppen boven de rij."""
    reeks = {}
    breedte = len(grid[r])
    for j in range(c + 1, breedte):
        w = getal(grid[r][j])
        if w is None:
            continue
        maand, jr = None, None
        for i in range(r - 1, -1, -1):  # kop kan ver boven de rij staan (lange lijsten)
            cel = grid[i][j] if j < len(grid[i]) else None
            maand = maand_van(cel)
            if maand:
                break
            mn = alleen_maandnaam(cel)
            if mn:  # maandnaam; zoek jaar erboven of links (samengevoegde cellen)
                for k in range(i - 1, max(-1, i - 5), -1):
                    for jj in range(j, -1, -1):
                        jr = jaar(grid[k][jj]) if jj < len(grid[k]) else None
                        if jr: break
                    if jr: break
                if jr:
                    maand = f"{jr:04d}-{mn:02d}"
                break
        if maand:
            reeks[maand] = w
    return reeks


def reeks_in_kolom(grid, r, c):
    """Index staat als kolomkop; maanden staan in de rijen eronder (links)."""
    reeks, huidig_jaar = {}, None
    for i in range(r + 1, len(grid)):
        rij = grid[i]
        w = getal(rij[c]) if c < len(rij) else None
        maand = None
        for j in range(0, min(c, len(rij))):
            jr = jaar(rij[j])
            if jr:
                huidig_jaar = jr
                continue
            maand = maand_van(rij[j], huidig_jaar)
            if not maand and huidig_jaar:
                mn = alleen_maandnaam(rij[j]) or (int(getal(rij[j])) if getal(rij[j]) and 1 <= getal(rij[j]) <= 12 and getal(rij[j]) == int(getal(rij[j])) else None)
                if mn:
                    maand = f"{huidig_jaar:04d}-{mn:02d}"
            if maand:
                break
        if maand and w is not None:
            reeks[maand] = w
    return reeks


def reeks_matrix(grid):
    """Jaren in de eerste kolom(men), maandnamen als kolomkoppen (jan..dec)."""
    for r, rij in enumerate(grid[:60]):
        kol_maand = {j: alleen_maandnaam(v) for j, v in enumerate(rij) if alleen_maandnaam(v)}
        if len(kol_maand) >= 6:
            reeks = {}
            for i in range(r + 1, len(grid)):
                jr = next((jaar(v) for v in grid[i][:3] if jaar(v)), None)
                if not jr:
                    continue
                for j, mn in kol_maand.items():
                    w = getal(grid[i][j]) if j < len(grid[i]) else None
                    if w is not None:
                        reeks[f"{jr:04d}-{mn:02d}"] = w
            if reeks:
                return reeks
    return {}


def _kol_maand(rij):
    return {j: alleen_maandnaam(v) for j, v in enumerate(rij) if alleen_maandnaam(v)}


def reeks_blok(grid, r, c):
    """Label (bv. 'K1' of NACE '2800') met eronder rijen per jaar en maandnamen als kolomkoppen.
    De maandkoppen staan net onder het label, of één keer bovenaan het blad (Statbel)."""
    kandidaten = [(h, h + 1) for h in range(r + 1, min(r + 4, len(grid)))]
    kandidaten += [(h, r + 1) for h in range(r - 1, -1, -1)]  # gemeenschappelijke kop erboven
    for h, start in kandidaten:
        kol_maand = _kol_maand(grid[h])
        if len(kol_maand) < 6:
            continue
        reeks = {}
        for i in range(start, len(grid)):
            jr = next((jaar(v) for v in grid[i][:3] if jaar(v)), None)
            if not jr:
                break  # einde van het blok (lege rij of volgend label)
            for j, mn in kol_maand.items():
                w = getal(grid[i][j]) if j < len(grid[i]) else None
                if w is not None:
                    reeks[f"{jr:04d}-{mn:02d}"] = w
        return reeks
    return {}


def reeks_lang(grid, spec):
    """Lange tabel met kolommen (bv. Statbel CPI): jaar, maand, waarde + optionele filter (basisjaar)."""
    for h, rij in enumerate(grid[:20]):
        koppen = {str(v).strip(): j for j, v in enumerate(rij) if v is not None}
        if all(k in koppen for k in (spec["jaar"], spec["maand"], spec["waarde"])):
            jy, jm, jw = koppen[spec["jaar"]], koppen[spec["maand"]], koppen[spec["waarde"]]
            filt = {koppen[k]: str(v) for k, v in spec.get("filter", {}).items() if k in koppen}
            reeks = {}
            for r in grid[h + 1:]:
                if any(str(getal(r[j]) if getal(r[j]) is None else int(getal(r[j]))) != v for j, v in filt.items() if j < len(r)):
                    continue
                jr, mn, w = jaar(r[jy]), getal(r[jm]), getal(r[jw])
                if jr and mn and 1 <= mn <= 12 and w is not None:
                    reeks[f"{jr:04d}-{int(mn):02d}"] = w
            return reeks
    return {}


def langste_reeks_zonder_label(grid):
    beste = reeks_matrix(grid)
    if len(beste) >= 3:
        return beste
    for r in range(min(len(grid), 60)):
        for c in range(len(grid[r])):
            if isinstance(grid[r][c], str) and getal(grid[r][c]) is None:
                k = reeks_in_kolom(grid, r, c)
                if len(k) > len(beste):
                    beste = k
    return beste


def zoek_label(grid, label_regex, uitsluiten=None, label_kolom=None):
    pat = re.compile(label_regex, re.I)
    uit = re.compile(uitsluiten, re.I) if uitsluiten else None
    beste = {}
    for r, rij in enumerate(grid):
        for c, v in enumerate(rij):
            if label_kolom is not None and c != label_kolom:
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool) and c <= 1 and float(v) == int(v):
                v = str(int(v))  # code als getal in de labelkolom (bv. 549)
            if not isinstance(v, str) or not pat.search(v) or (uit and uit.search(v)):
                continue
            for kand in (reeks_blok(grid, r, c), reeks_in_rij(grid, r, c), reeks_in_kolom(grid, r, c)):
                if len(kand) > len(beste):
                    beste = kand
    return beste


def ontdek_codes(grid, regex):
    """Voor indexen met variabele codes (bv. OW123): elke gevonden code wordt een reeks."""
    pat = re.compile(regex, re.I)
    gevonden = {}
    for r, rij in enumerate(grid):
        for c, v in enumerate(rij):
            if isinstance(v, str):
                m = pat.search(v)
                if m:
                    code = re.sub(r"[\s-]", "", m.group(1)).upper()
                    reeks = max((reeks_in_rij(grid, r, c), reeks_in_kolom(grid, r, c)), key=len)
                    if len(reeks) > len(gevonden.get(code, {})):
                        gevonden[code] = reeks
    return gevonden


# ---------------------------------------------------------------- downloaden
def direct_url(u):
    """Office-viewer links (view.officeapps.live.com) omzetten naar het echte bestand."""
    p = urlparse(u)
    if "officeapps" in p.netloc:
        src = parse_qs(p.query).get("src")
        if src:
            return unquote(src[0])
    return u


def download_bron(sleutel, bron, sessie):
    from bs4 import BeautifulSoup
    map_ = DOWNLOADS / sleutel
    map_.mkdir(parents=True, exist_ok=True)
    urls = [direct_url(u) for u in bron.get("extra_bestanden", [])]
    for pagina in [bron["pagina"]] + bron.get("extra_paginas", []):
        try:
            resp = sessie.get(pagina, timeout=60)
            resp.raise_for_status()
            soup = BeautifulSoup(resp.text, "html.parser")
            for a in soup.find_all("a", href=True):
                u = direct_url(urljoin(pagina, a["href"]))
                if re.search(bron["link_regex"], u, re.I) and u not in urls:
                    urls.append(u)
        except Exception as e:
            log(f"  ! pagina niet bereikbaar: {pagina} ({e})")
    bestanden = []
    for u in urls:
        naam = unquote(Path(urlparse(u).path).name) or "bestand"
        doel = map_ / naam
        try:
            r = sessie.get(u, timeout=120)
            r.raise_for_status()
            doel.write_bytes(r.content)
            bestanden.append(doel)
            log(f"  ↓ {naam} ({len(r.content)//1024} kB)")
        except Exception as e:
            log(f"  ! download mislukt: {u} ({e})")
    return bestanden


# ---------------------------------------------------------------- database
def laad_db():
    if DB.exists():
        return json.loads(DB.read_text(encoding="utf-8"))
    return {"indices": {}, "runs": []}


def bewaar_db(db):
    DATA.mkdir(exist_ok=True)
    DB.write_text(json.dumps(db, ensure_ascii=False, indent=1), encoding="utf-8")


def zet_waarde(db, code, meta, maand, waarde, bron, nu, wijzigingen):
    idx = db["indices"].setdefault(code, {"waarden": {}})
    idx.update({k: meta[k] for k in META_SLEUTELS if k in meta})
    oud = idx["waarden"].get(maand)
    if oud and oud.get("handmatig") and bron != "handmatig":
        return
    if oud is None:
        wijzigingen.append(f"NIEUW  {code} {maand} = {waarde}")
    elif abs(oud["w"] - waarde) > 1e-9:
        wijzigingen.append(f"HERZIEN {code} {maand}: {oud['w']} -> {waarde}")
    else:
        return
    idx["waarden"][maand] = {"w": waarde, "bron": bron, "op": nu, **({"handmatig": True} if bron == "handmatig" else {})}


def lees_handmatig(db, cfg, nu, wijzigingen):
    if not HANDMATIG.exists():
        return
    meta = {i["code"]: i for i in cfg["indices"]}
    with open(HANDMATIG, encoding="utf-8-sig") as f:
        for rij in csv.reader(f, delimiter=";"):
            if len(rij) < 3 or rij[0].strip().startswith("#") or rij[0].strip().lower() == "code":
                continue
            code, maand, w = rij[0].strip(), maand_van(rij[1].strip()), getal(rij[2])
            if maand and w is not None:
                m = meta.get(code, {"naam": code, "offset_vs": -1, "offset_aanbesteding": -1})
                zet_waarde(db, code, m, maand, w, "handmatig", nu, wijzigingen)


# ---------------------------------------------------------------- hoofdlogica
def run(cfg, diagnose=False):
    import requests
    sessie = requests.Session(); sessie.headers.update(UA)
    db = laad_db()
    nu = dt.datetime.now().isoformat(timespec="seconds")
    wijzigingen, status = [], {}
    tabellen_per_bron, bestanden_per_bron = {}, {}

    for sleutel, bron in cfg["bronnen"].items():
        log(f"Bron: {bron['naam']}")
        bestanden = download_bron(sleutel, bron, sessie)
        tabellen = []
        for b in bestanden:
            try:
                tabellen += [(b.name, blad, grid) for blad, grid in lees_tabellen(b)]
            except Exception as e:
                log(f"  ! kan {b.name} niet lezen ({e})")
        tabellen_per_bron[sleutel] = tabellen
        bestanden_per_bron[sleutel] = bestanden
        status[sleutel] = {"naam": bron["naam"], "url": bron["pagina"], "bestanden": len(bestanden), "ok": bool(bestanden)}

    if diagnose:
        rapport = DATA / "diagnose.txt"
        with open(rapport, "w", encoding="utf-8") as f:
            for sleutel, tabellen in tabellen_per_bron.items():
                for bestand, blad, grid in tabellen:
                    f.write(f"\n===== [{sleutel}] {bestand} / blad '{blad}' ({len(grid)} rijen)\n")
                    for rij in grid[:45]:
                        f.write(" | ".join("" if v is None else str(v)[:18] for v in rij[:16]) + "\n")
        log(f"Diagnoserapport geschreven: {rapport}")

    for ind in cfg["indices"]:
        tabellen = tabellen_per_bron.get(ind["bron"], [])
        if ind.get("bestand_regex"):
            tabellen = [t for t in tabellen if re.search(ind["bestand_regex"], t[0], re.I)]
        if ind.get("blad_regex"):
            tabellen = [t for t in tabellen if re.search(ind["blad_regex"], t[1], re.I)] or tabellen
        meta = dict(ind, bron_url=cfg["bronnen"][ind["bron"]]["pagina"])
        if ind.get("pdf"):
            spec, beste, waar = ind["pdf"], {}, ""
            for pad in bestanden_per_bron.get(ind["bron"], []):
                if pad.suffix.lower() != ".pdf" or not re.search(ind.get("bestand_regex", "."), pad.name, re.I):
                    continue
                try:
                    tekst = pdf_tekst(pad)
                    reeks = reeks_pdf_T(tekst, spec["kolom"]) if spec["type"] == "T" else \
                        reeks_pdf_s(tekst, spec.get("grootte", "c"), spec.get("categorie", "A"))
                except Exception as e:
                    log(f"  ! kan {pad.name} niet lezen ({e})"); reeks = {}
                if reeks and (not beste or max(reeks) > max(beste)):
                    beste, waar = reeks, pad.name
            if beste:
                laatste = max(beste)
                log(f"  ✓ {ind['code']}: {len(beste)} maanden, laatste {laatste} = {beste[laatste]}  ({waar})")
                for maand, w in beste.items():
                    zet_waarde(db, ind["code"], meta, maand, w, waar, nu, wijzigingen)
            else:
                log(f"  ? {ind['code']}: niet gevonden in de PDF's")
                db["indices"].setdefault(ind["code"], {"waarden": {}}).update(
                    {k: meta[k] for k in META_SLEUTELS if k in meta})
            continue
        if ind.get("ontdek_regex"):
            totaal = {}
            for bestand, blad, grid in tabellen:
                for code, reeks in ontdek_codes(grid, ind["ontdek_regex"]).items():
                    if len(reeks) > len(totaal.get(code, ({}, ""))[0]):
                        totaal[code] = (reeks, f"{bestand} / {blad}")
            for code, (reeks, waar) in totaal.items():
                for maand, w in reeks.items():
                    zet_waarde(db, code, dict(meta, naam=f"Index {code}"), maand, w, waar, nu, wijzigingen)
            log(f"  {ind['code']}: {len(totaal)} codes ontdekt" if totaal else f"  ? {ind['code']}: niets gevonden")
            continue
        beste, waar = {}, ""
        for bestand, blad, grid in tabellen:
            if ind.get("lang"):
                reeks = reeks_lang(grid, ind["lang"])
            elif ind.get("label_regex"):
                reeks = zoek_label(grid, ind["label_regex"], ind.get("uitsluiten_regex"), ind.get("label_kolom"))
            else:
                reeks = langste_reeks_zonder_label(grid)
            # voorkeur: de reeks die het verst loopt (actueelste bestand), daarna de langste
            if reeks and (not beste or (max(reeks), len(reeks)) > (max(beste), len(beste))):
                beste, waar = reeks, f"{bestand} / {blad}"
        if beste:
            laatste = max(beste)
            log(f"  ✓ {ind['code']}: {len(beste)} maanden, laatste {laatste} = {beste[laatste]}  ({waar})")
            for maand, w in beste.items():
                zet_waarde(db, ind["code"], meta, maand, w, waar, nu, wijzigingen)
        else:
            log(f"  ? {ind['code']}: niet gevonden in de bronbestanden (vul eventueel handmatig.csv aan)")
            db["indices"].setdefault(ind["code"], {"waarden": {}}).update(
                {k: meta[k] for k in META_SLEUTELS if k in meta})

    lees_handmatig(db, cfg, nu, wijzigingen)
    db["runs"] = (db.get("runs", []) + [{"op": nu, "status": status, "wijzigingen": wijzigingen[:400],
                                          "aantal_wijzigingen": len(wijzigingen)}])[-36:]
    bewaar_db(db)
    for w in wijzigingen[:60]:
        log("  " + w)
    log(f"Klaar: {len(wijzigingen)} nieuwe/herziene waarden.")
    return db


def exporteer_excel(db):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Historiek"
    codes = sorted(db["indices"])
    maanden = sorted({m for i in db["indices"].values() for m in i["waarden"]}, reverse=True)
    ws.append(["Maand"] + codes)
    ws.append(["Naam"] + [db["indices"][c].get("naam", c) for c in codes])
    for m in maanden:
        ws.append([m] + [db["indices"][c]["waarden"].get(m, {}).get("w") for c in codes])
    for cel in ws[1] + ws[2]:
        cel.font = Font(bold=True); cel.fill = PatternFill("solid", fgColor="E8EEF4")
    ws.freeze_panes = "B3"
    ws2 = wb.create_sheet("Laatste waarden")
    ws2.append(["Code", "Naam", "Laatste maand", "Waarde", "Vorige maand", "Waarde vorige", "Bron"])
    for c in codes:
        w = db["indices"][c]["waarden"]
        ms = sorted(w)
        if ms:
            vor = ms[-2] if len(ms) > 1 else None
            ws2.append([c, db["indices"][c].get("naam"), ms[-1], w[ms[-1]]["w"], vor, w[vor]["w"] if vor else None,
                        db["indices"][c].get("bron_url")])
        else:
            ws2.append([c, db["indices"][c].get("naam"), None, None, None, None, db["indices"][c].get("bron_url")])
    for cel in ws2[1]:
        cel.font = Font(bold=True)
    wb.save(BASIS / "Indices_historiek.xlsx")


def bouw_dashboard(db):
    sjabloon = (BASIS / "dashboard_sjabloon.html").read_text(encoding="utf-8")
    data = json.dumps({"indices": db["indices"], "runs": db.get("runs", [])[-12:],
                       "gegenereerd": dt.datetime.now().isoformat(timespec="minutes")}, ensure_ascii=False)
    (BASIS / "dashboard.html").write_text(sjabloon.replace("/*__DATA__*/null", data), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--diagnose", action="store_true")
    ap.add_argument("--alleen-dashboard", action="store_true")
    a = ap.parse_args()
    cfg = json.loads((BASIS / "config.json").read_text(encoding="utf-8"))
    try:
        if a.alleen_dashboard:
            db = laad_db(); lees_handmatig(db, cfg, dt.datetime.now().isoformat(timespec="seconds"), []); bewaar_db(db)
        else:
            db = run(cfg, a.diagnose)
        exporteer_excel(db)
        bouw_dashboard(db)
        log(f"Dashboard: {BASIS / 'dashboard.html'}")
    except Exception:
        log("FOUT:\n" + traceback.format_exc())
        sys.exit(1)


if __name__ == "__main__":
    main()
