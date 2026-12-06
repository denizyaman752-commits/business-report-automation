"""
BUSINESS REPORT AUTOMATION – Version 1.1 (alles in einer Datei)

Was das Programm macht:
  1. Excel- oder CSV-Datei einlesen
  2. Jede Zeile prüfen (leere Felder, falsches Datum, negative Werte, doppelte Rechnungen)
  3. Fehler mit Excel-Zeilennummer anzeigen
  4. Statistiken berechnen: Umsatz pro Kunde, Produkt, Region und Monat
  5. Diagramme als PNG speichern
  6. Alles in eine Excel-Auswertung schreiben (ein Blatt pro Statistik + Fehlerliste)
  7. Einen professionellen PDF-Bericht erstellen
  8. Einen fertigen GitHub-Ordner vorbereiten (README.md + Programm + Beispielbild)

Ergebnisse landen im Ordner "ergebnisse" neben diesem Programm.

GitHub-Upload direkt aus Python:
  python3 report_automation.py github
  (fragt einmal nach deinem GitHub-Token – die Eingabe bleibt unsichtbar)

Starten:
  - In IDLE: Datei öffnen und F5 drücken
  - Im Terminal: python3 report_automation.py
  - Mit eigener Datei: python3 report_automation.py meine_datei.xlsx

Gibt es noch keine Beispieldatei, wird sie automatisch neben diesem Programm erstellt.
Benötigt: pip3 install pandas openpyxl matplotlib reportlab
"""

import base64
import getpass
import json
import logging
import random
import shutil
import ssl
import sys
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path

import matplotlib

matplotlib.use("Agg")  # Diagramme nur als Datei speichern, kein Fenster öffnen
import matplotlib.pyplot as plt
import matplotlib.ticker
import pandas as pd

# ============================================================
# 1. EINSTELLUNGEN
# ============================================================

ORDNER = Path(__file__).resolve().parent
BEISPIEL_DATEI = ORDNER / "beispiel_umsaetze.xlsx"
ERGEBNIS_ORDNER = ORDNER / "ergebnisse"
GITHUB_ORDNER = ORDNER / "github_upload"
REPO_NAME = "business-report-automation"
REPO_BESCHREIBUNG = "Automatisierte Verkaufsberichte aus Excel/CSV: Datenprüfung, Statistiken, Diagramme, PDF"
FIRMA = "Business Report Automation"   # erscheint im PDF-Kopf – für Kunden anpassen

MONATE = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
FARBE = "#2563EB"  # einheitliches Blau für alle Diagramme

PFLICHT_SPALTEN = ["Datum", "Rechnungsnr", "Kunde", "Produkt", "Menge", "Einzelpreis", "Region"]
ERLAUBTE_ENDUNGEN = {".xlsx", ".csv"}

logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
log = logging.getLogger("report")


class DateiFehler(Exception):
    """Wird ausgelöst, wenn eine Datei nicht gelesen werden kann."""


# ============================================================
# 2. BEISPIELDATEN ERZEUGEN (mit 5 absichtlichen Fehlern)
# ============================================================

def beispieldaten_erzeugen(ziel: Path) -> None:
    random.seed(42)  # gleiche Daten bei jedem Lauf
    kunden = ["Müller GmbH", "Yilmaz Ticaret", "Schneider AG", "Demir Lojistik", "Becker KG"]
    produkte = {"Bürostuhl": 189.0, "Schreibtisch": 349.0, "Monitor": 229.0, "Tastatur": 49.9}
    regionen = ["Nord", "Süd", "West", "Ost"]

    zeilen = []
    start = date(2026, 1, 1)
    for i in range(1, 121):
        produkt = random.choice(list(produkte))
        zeilen.append({
            "Datum": (start + timedelta(days=random.randint(0, 330))).strftime("%d.%m.%Y"),
            "Rechnungsnr": f"RE-{1000 + i}",
            "Kunde": random.choice(kunden),
            "Produkt": produkt,
            "Menge": random.randint(1, 20),
            "Einzelpreis": produkte[produkt],
            "Region": random.choice(regionen),
        })

    zeilen[5]["Menge"] = -3                                  # negative Menge
    zeilen[12]["Kunde"] = None                               # leeres Feld
    zeilen[20]["Datum"] = "31.02.2026"                       # Datum gibt es nicht
    zeilen[33]["Einzelpreis"] = "abc"                        # keine Zahl
    zeilen[47]["Rechnungsnr"] = zeilen[46]["Rechnungsnr"]    # doppelt

    pd.DataFrame(zeilen).to_excel(ziel, index=False)
    log.info("Beispieldatei erstellt: %s", ziel.name)


# ============================================================
# 3. DATEI EINLESEN
# ============================================================

def datei_laden(pfad) -> pd.DataFrame:
    pfad = Path(pfad)
    if not pfad.exists():
        raise DateiFehler(f"Datei nicht gefunden: {pfad}")

    endung = pfad.suffix.lower()
    if endung not in ERLAUBTE_ENDUNGEN:
        raise DateiFehler(f"Dateiformat {endung} wird nicht unterstützt. Erlaubt: .xlsx, .csv")

    log.info("Lade Datei: %s", pfad.name)
    if endung == ".xlsx":
        df = pd.read_excel(pfad)
    else:
        # sep=None erkennt Komma oder Semikolon automatisch (deutsche CSVs nutzen ";")
        df = pd.read_csv(pfad, sep=None, engine="python")

    df.columns = [str(s).strip() for s in df.columns]   # " Kunde " -> "Kunde"

    fehlende = [s for s in PFLICHT_SPALTEN if s not in df.columns]
    if fehlende:
        raise DateiFehler(f"Es fehlen Pflichtspalten: {fehlende}")

    log.info("%d Zeilen geladen", len(df))
    return df


# ============================================================
# 4. DATEN PRÜFEN
# ============================================================

def daten_pruefen(df: pd.DataFrame):
    """Gibt (saubere_daten, fehler) zurück. Fehlerhafte Zeilen werden gemeldet, nicht still gelöscht."""
    df = df.copy()
    fehler_liste = []

    def fehler(idx, spalte, problem):
        # +2: Python zählt ab 0, Excel ab 1, und Zeile 1 ist die Überschrift
        fehler_liste.append({"Zeile": idx + 2, "Spalte": spalte, "Problem": problem})

    # Leere Pflichtfelder
    for spalte in PFLICHT_SPALTEN:
        for idx in df.index[df[spalte].isna()]:
            fehler(idx, spalte, "Feld ist leer")

    # Gültiges Datum
    df["Datum"] = pd.to_datetime(df["Datum"], errors="coerce", dayfirst=True)
    for idx in df.index[df["Datum"].isna()]:
        fehler(idx, "Datum", "Ungültiges Datum")

    # Menge und Preis: Zahl und größer 0
    for spalte in ["Menge", "Einzelpreis"]:
        df[spalte] = pd.to_numeric(df[spalte], errors="coerce")
        for idx in df.index[df[spalte].isna()]:
            fehler(idx, spalte, "Keine gültige Zahl")
        for idx in df.index[df[spalte] <= 0]:
            fehler(idx, spalte, "Wert muss größer als 0 sein")

    # Doppelte Rechnungsnummern
    doppelt = df["Rechnungsnr"].duplicated(keep="first") & df["Rechnungsnr"].notna()
    for idx in df.index[doppelt]:
        fehler(idx, "Rechnungsnr", "Rechnungsnummer doppelt")

    fehler_df = pd.DataFrame(fehler_liste, columns=["Zeile", "Spalte", "Problem"])
    fehler_df = fehler_df.drop_duplicates().sort_values("Zeile").reset_index(drop=True)

    kaputte_zeilen = set(fehler_df["Zeile"] - 2)
    sauber = df.loc[~df.index.isin(kaputte_zeilen)].reset_index(drop=True)
    sauber["Umsatz"] = sauber["Menge"] * sauber["Einzelpreis"]

    log.info("Prüfung fertig: %d gültige Zeilen, %d Fehler", len(sauber), len(fehler_df))
    return sauber, fehler_df


# ============================================================
# 5. FORMATIERUNG
# ============================================================

def betrag_formatieren(betrag: float, waehrung: str = "€") -> str:
    """245329.2 -> '245.329,20 €' (Deutschland und Türkei schreiben Beträge gleich)."""
    us = f"{betrag:,.2f}"                                          # '245,329.20'
    lokal = us.replace(",", "X").replace(".", ",").replace("X", ".")  # X = Platzhalter
    return f"{lokal} {waehrung}"


# ============================================================
# 6. STATISTIKEN
# ============================================================

def statistiken_berechnen(sauber: pd.DataFrame) -> dict:
    """Gibt ein Dictionary mit einer Tabelle pro Auswertung zurück."""

    def gruppieren(spalte):
        return (
            sauber.groupby(spalte)
            .agg(Umsatz=("Umsatz", "sum"), Rechnungen=("Rechnungsnr", "count"), **{"Stück": ("Menge", "sum")})
            .sort_values("Umsatz", ascending=False)
            .reset_index()
        )

    # Monat als Zahl (für richtige Reihenfolge) und als Name (für die Anzeige)
    monate = sauber.assign(Monat_Nr=sauber["Datum"].dt.month)
    pro_monat = (
        monate.groupby("Monat_Nr")
        .agg(Umsatz=("Umsatz", "sum"), Rechnungen=("Rechnungsnr", "count"))
        .reset_index()
        .sort_values("Monat_Nr")
    )
    pro_monat.insert(0, "Monat", pro_monat["Monat_Nr"].map(lambda m: MONATE[m - 1]))
    pro_monat = pro_monat.drop(columns="Monat_Nr")

    gesamt = sauber["Umsatz"].sum()
    uebersicht = pd.DataFrame({
        "Kennzahl": ["Gesamtumsatz", "Rechnungen", "Durchschnitt pro Rechnung", "Verkaufte Stück"],
        "Wert": [
            betrag_formatieren(gesamt),
            str(len(sauber)),
            betrag_formatieren(gesamt / len(sauber)) if len(sauber) else "-",
            str(int(sauber["Menge"].sum())),
        ],
    })

    return {
        "Übersicht": uebersicht,
        "Kunden": gruppieren("Kunde"),
        "Produkte": gruppieren("Produkt"),
        "Regionen": gruppieren("Region"),
        "Monate": pro_monat,
    }


# ============================================================
# 7. DIAGRAMME
# ============================================================

def _achse_in_euro(ax, achse="x"):
    """Achsenbeschriftung als '12.000 €' statt '12000'."""
    fmt = matplotlib.ticker.FuncFormatter(lambda v, _: betrag_formatieren(v).replace(",00", ""))
    (ax.xaxis if achse == "x" else ax.yaxis).set_major_formatter(fmt)


def _stil(ax, titel):
    ax.set_title(titel, fontsize=14, fontweight="bold", loc="left", pad=12)
    for seite in ["top", "right"]:
        ax.spines[seite].set_visible(False)
    ax.grid(axis="both", alpha=0.25)
    ax.set_axisbelow(True)


def diagramme_erstellen(stats: dict, ordner: Path) -> list[Path]:
    ordner.mkdir(exist_ok=True)
    dateien = []

    # 1) Umsatz pro Kunde – liegende Balken, größter oben
    kunden = stats["Kunden"].sort_values("Umsatz")
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.barh(kunden["Kunde"], kunden["Umsatz"], color=FARBE)
    _stil(ax, "Umsatz pro Kunde")
    _achse_in_euro(ax, "x")
    dateien.append(_speichern(fig, ordner / "umsatz_kunden.png"))

    # 2) Umsatz pro Monat – Linie mit Punkten
    monate = stats["Monate"]
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.plot(monate["Monat"], monate["Umsatz"], color=FARBE, marker="o", linewidth=2.5)
    ax.fill_between(monate["Monat"], monate["Umsatz"], color=FARBE, alpha=0.08)
    _stil(ax, "Umsatz pro Monat")
    _achse_in_euro(ax, "y")
    ax.set_ylim(bottom=0)
    dateien.append(_speichern(fig, ordner / "umsatz_monate.png"))

    # 3) Umsatz pro Produkt – stehende Balken mit Wert darüber
    produkte = stats["Produkte"]
    fig, ax = plt.subplots(figsize=(9, 5))
    balken = ax.bar(produkte["Produkt"], produkte["Umsatz"], color=FARBE)
    ax.bar_label(balken, labels=[betrag_formatieren(round(v)).replace(",00", "") for v in produkte["Umsatz"]], padding=4)
    _stil(ax, "Umsatz pro Produkt")
    _achse_in_euro(ax, "y")
    dateien.append(_speichern(fig, ordner / "umsatz_produkte.png"))

    return dateien


def _speichern(fig, pfad: Path) -> Path:
    fig.tight_layout()
    fig.savefig(pfad, dpi=150)
    plt.close(fig)  # Speicher freigeben
    log.info("Diagramm gespeichert: %s", pfad.name)
    return pfad


# ============================================================
# 8. EXCEL-AUSWERTUNG
# ============================================================

def excel_auswertung_speichern(stats: dict, fehler: pd.DataFrame, pfad: Path) -> Path:
    """Ein Blatt pro Statistik plus ein Blatt mit allen gefundenen Fehlern."""
    pfad.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(pfad, engine="openpyxl") as writer:
        for name, tabelle in stats.items():
            tabelle.to_excel(writer, sheet_name=name, index=False)
        fehler.to_excel(writer, sheet_name="Fehler", index=False)

        # Spaltenbreite automatisch anpassen und Umsatz als Euro formatieren
        for blatt in writer.book.worksheets:
            for spalte in blatt.columns:
                breite = max(len(str(zelle.value or "")) for zelle in spalte) + 3
                blatt.column_dimensions[spalte[0].column_letter].width = min(breite, 40)
                if spalte[0].value == "Umsatz":
                    for zelle in spalte[1:]:
                        zelle.number_format = '#,##0.00 "€"'

    log.info("Excel-Auswertung gespeichert: %s", pfad.name)
    return pfad


# ============================================================
# 9. PDF-BERICHT
# ============================================================

def _schrift_registrieren() -> tuple[str, str]:
    """Nutzt Arial vom Mac (kann ş, ğ, ı, ü, €). Ohne Arial: eingebaute Helvetica."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    kandidaten = [
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
        ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ]
    for normal, fett in kandidaten:
        if Path(normal).exists() and Path(fett).exists():
            pdfmetrics.registerFont(TTFont("Arial", normal))
            pdfmetrics.registerFont(TTFont("Arial-Bold", fett))
            return "Arial", "Arial-Bold"
    return "Helvetica", "Helvetica-Bold"


def pdf_bericht_erstellen(stats: dict, fehler: pd.DataFrame, diagramme: list[Path],
                          quelle: str, pfad: Path) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    normal, fett = _schrift_registrieren()
    blau = colors.HexColor(FARBE)
    grau = colors.HexColor("#F1F5F9")

    titel = ParagraphStyle("titel", fontName=fett, fontSize=22, leading=26, spaceAfter=4)
    unter = ParagraphStyle("unter", fontName=normal, fontSize=10, textColor=colors.HexColor("#64748B"), spaceAfter=18)
    h2 = ParagraphStyle("h2", fontName=fett, fontSize=14, leading=18, spaceBefore=14, spaceAfter=8)
    text = ParagraphStyle("text", fontName=normal, fontSize=10, leading=14)

    def tabelle(df: pd.DataFrame, breiten=None, kopf=True, zahlen_rechts=True) -> Table:
        """Tabelle im Firmenstil. kopf=False: ohne Überschriftzeile."""
        df = df.copy()
        if "Umsatz" in df.columns:
            df["Umsatz"] = df["Umsatz"].map(betrag_formatieren)
        daten = ([list(df.columns)] if kopf else []) + df.astype(str).values.tolist()
        breiten = breiten or [16 * cm / len(df.columns)] * len(df.columns)
        t = Table(daten, colWidths=breiten, repeatRows=1 if kopf else 0, hAlign="LEFT")
        stil = [
            ("FONT", (0, 0), (-1, -1), normal, 9),
            ("ROWBACKGROUNDS", (0, 1 if kopf else 0), (-1, -1), [colors.white, grau]),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]
        if kopf:
            stil += [("FONT", (0, 0), (-1, 0), fett, 9),
                     ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                     ("BACKGROUND", (0, 0), (-1, 0), blau)]
        if zahlen_rechts:
            stil.append(("ALIGN", (1, 0), (-1, -1), "RIGHT"))
        t.setStyle(TableStyle(stil))
        return t

    def fusszeile(canvas, doc):
        canvas.saveState()
        canvas.setFont(normal, 8)
        canvas.setFillColor(colors.HexColor("#94A3B8"))
        canvas.drawString(2 * cm, 1.2 * cm, f"{FIRMA} – automatisch erstellt")
        canvas.drawRightString(A4[0] - 2 * cm, 1.2 * cm, f"Seite {doc.page}")
        canvas.restoreState()

    inhalt = [
        Paragraph("Umsatzbericht", titel),
        Paragraph(f"Quelle: {quelle} · erstellt am {datetime.now():%d.%m.%Y um %H:%M} Uhr", unter),
        Paragraph("Übersicht", h2),
        tabelle(stats["Übersicht"], [10 * cm, 6 * cm], kopf=False),
        Paragraph("Umsatz pro Monat", h2),
        Image(str(diagramme[1]), width=16 * cm, height=8.9 * cm),
        PageBreak(),
        Paragraph("Umsatz pro Kunde", h2),
        Image(str(diagramme[0]), width=16 * cm, height=8.9 * cm),
        Spacer(1, 6),
        tabelle(stats["Kunden"]),
        Paragraph("Umsatz pro Produkt", h2),
        tabelle(stats["Produkte"]),
        PageBreak(),
        Paragraph("Umsatz pro Region", h2),
        tabelle(stats["Regionen"]),
        Paragraph("Datenqualität", h2),
    ]

    if fehler.empty:
        inhalt.append(Paragraph("Alle Zeilen der Eingabedatei sind gültig.", text))
    else:
        inhalt.append(Paragraph(
            f"{len(fehler)} Einträge wurden nicht berücksichtigt. Bitte in der Originaldatei korrigieren "
            "(Zeilennummern entsprechen Excel):", text))
        inhalt.append(Spacer(1, 6))
        inhalt.append(tabelle(fehler, [2 * cm, 4 * cm, 10 * cm], zahlen_rechts=False))

    pfad.parent.mkdir(exist_ok=True)
    doc = SimpleDocTemplate(str(pfad), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm, title="Umsatzbericht", author=FIRMA)
    doc.build(inhalt, onFirstPage=fusszeile, onLaterPages=fusszeile)
    log.info("PDF-Bericht gespeichert: %s", pfad.name)
    return pfad


# ============================================================
# 10. GITHUB-ORDNER VORBEREITEN
# ============================================================

README_TEXT = """# Business Report Automation

Automatisiert wiederkehrende Verkaufsberichte. Das Programm liest eine Excel- oder CSV-Datei ein, \
prüft jede Zeile, meldet Fehler mit der Excel-Zeilennummer und erstellt Statistiken, Diagramme, \
eine Excel-Auswertung und einen fertigen PDF-Bericht.

**Ergebnis:** Was ein Mitarbeiter jeden Monat von Hand in Excel zusammenstellt, erledigt das Programm in wenigen Sekunden.

## Funktionen

- Liest `.xlsx` und `.csv` (Komma oder Semikolon)
- Prüft Pflichtspalten, leere Felder, ungültige Daten, negative Werte und doppelte Rechnungsnummern
- Umsatz pro Kunde, Produkt, Region und Monat
- Diagramme als PNG
- Excel-Auswertung mit einem Blatt pro Statistik und einer Fehlerliste
- PDF-Bericht mit Übersicht, Diagrammen, Tabellen und Datenqualität
- Beträge im deutschen und türkischen Format (`245.329,20 €`, `1.500,00 ₺`)
- Eingebauter Selbsttest bei jedem Start

## Installation

```bash
pip3 install pandas openpyxl matplotlib reportlab
```

## Benutzung

```bash
python3 report_automation.py                  # mit Beispieldaten
python3 report_automation.py meine_datei.xlsx # mit eigener Datei
```

Ergebnisse im Ordner `ergebnisse/`: `bericht.pdf`, `auswertung.xlsx` und die Diagramme.

## Beispiel

![Umsatz pro Kunde](umsatz_kunden.png)

![Umsatz pro Monat](umsatz_monate.png)

Ein Beispielbericht liegt bei: [bericht.pdf](bericht.pdf)

## Geplant

- [ ] Bericht wahlweise auf Türkisch
- [ ] Automatischer E-Mail-Versand
"""


def github_ordner_vorbereiten(diagramme: list[Path], pdf: Path) -> Path:
    """Legt alle Dateien, die auf GitHub gehören, in einen eigenen Ordner."""
    GITHUB_ORDNER.mkdir(exist_ok=True)
    (GITHUB_ORDNER / "README.md").write_text(README_TEXT, encoding="utf-8")
    shutil.copy(Path(__file__).resolve(), GITHUB_ORDNER / "report_automation.py")
    shutil.copy(diagramme[0], GITHUB_ORDNER / "umsatz_kunden.png")
    shutil.copy(diagramme[1], GITHUB_ORDNER / "umsatz_monate.png")
    shutil.copy(pdf, GITHUB_ORDNER / "bericht.pdf")
    log.info("GitHub-Ordner vorbereitet: %s", GITHUB_ORDNER.name)
    return GITHUB_ORDNER


# ============================================================
# 10b. DIREKT AUF GITHUB HOCHLADEN (über die GitHub-API)
# ============================================================

def _ssl_kontext():
    """Auf dem Mac fehlen Python manchmal die Zertifikate – certifi hilft, falls installiert."""
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        return ssl.create_default_context()


def _github(methode: str, pfad: str, token: str, daten: dict | None = None):
    """Eine Anfrage an api.github.com. Gibt (Statuscode, Antwort als dict) zurück."""
    anfrage = urllib.request.Request(
        "https://api.github.com" + pfad,
        method=methode,
        data=json.dumps(daten).encode() if daten is not None else None,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "User-Agent": "report-automation",
        },
    )
    try:
        with urllib.request.urlopen(anfrage, context=_ssl_kontext(), timeout=30) as antwort:
            return antwort.status, json.loads(antwort.read() or b"{}")
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read() or b"{}")


def github_hochladen() -> int:
    if not GITHUB_ORDNER.exists():
        print("Ordner github_upload fehlt. Bitte erst einmal normal starten: python3 report_automation.py")
        return 1

    print("GitHub-Token einfügen (Cmd+V) und Enter drücken. Man sieht beim Einfügen nichts – das ist normal.")
    token = getpass.getpass("Token: ").strip()

    status, nutzer = _github("GET", "/user", token)
    if status != 200:
        print("Token ungültig oder abgelaufen. Bitte einen neuen Token erstellen (Haken bei 'repo').")
        return 1
    name = nutzer["login"]
    print(f"Angemeldet als {name}")

    # Repository anlegen (existiert es schon, einfach weitermachen)
    status, antwort = _github("POST", "/user/repos", token,
                              {"name": REPO_NAME, "description": REPO_BESCHREIBUNG, "private": False})
    if status == 201:
        print(f"Repository {REPO_NAME} erstellt")
    elif status == 422:
        print(f"Repository {REPO_NAME} gibt es schon – Dateien werden aktualisiert")
    else:
        print(f"Repository konnte nicht erstellt werden: {antwort.get('message')}")
        return 1

    # Jede Datei einzeln hochladen (vorhandene werden überschrieben)
    for datei in sorted(GITHUB_ORDNER.iterdir()):
        if not datei.is_file() or datei.name.startswith("."):
            continue
        pfad = f"/repos/{name}/{REPO_NAME}/contents/{datei.name}"
        status, vorhanden = _github("GET", pfad, token)
        daten = {
            "message": f"{datei.name} aktualisiert",
            "content": base64.b64encode(datei.read_bytes()).decode(),
        }
        if status == 200:
            daten["sha"] = vorhanden["sha"]   # nötig, um eine vorhandene Datei zu ersetzen
        status, antwort = _github("PUT", pfad, token, daten)
        if status in (200, 201):
            print(f"  ✓ {datei.name}")
        else:
            print(f"  ✗ {datei.name}: {antwort.get('message')}")
            return 1

    print(f"\nFertig! Dein Projekt: https://github.com/{name}/{REPO_NAME}")
    return 0


# ============================================================
# 11. SELBSTTEST (läuft bei jedem Start, dauert unter 1 Sekunde)
# ============================================================

def selbsttest() -> None:
    assert betrag_formatieren(245329.2) == "245.329,20 €"
    assert betrag_formatieren(1500, "₺") == "1.500,00 ₺"
    assert betrag_formatieren(-42.1) == "-42,10 €"

    basis = {"Datum": "01.03.2026", "Rechnungsnr": "RE-1", "Kunde": "Test", "Produkt": "Monitor",
             "Menge": 2, "Einzelpreis": 100.0, "Region": "Nord"}

    sauber, fehler = daten_pruefen(pd.DataFrame([basis, {**basis, "Rechnungsnr": "RE-2"}]))
    assert fehler.empty and sauber["Umsatz"].sum() == 400.0

    _, fehler = daten_pruefen(pd.DataFrame([{**basis, "Menge": -1}]))
    assert "größer als 0" in fehler.loc[0, "Problem"]

    _, fehler = daten_pruefen(pd.DataFrame([basis, basis]))
    assert fehler.loc[0, "Zeile"] == 3

    # Statistik: zwei Kunden, größter Umsatz muss oben stehen
    sauber, _ = daten_pruefen(pd.DataFrame([basis, {**basis, "Rechnungsnr": "RE-2", "Kunde": "Groß", "Menge": 5}]))
    stats = statistiken_berechnen(sauber)
    assert stats["Kunden"].loc[0, "Kunde"] == "Groß"
    assert stats["Monate"].loc[0, "Monat"] == "Mär"

    print("Selbsttest: OK\n")


# ============================================================
# 12. HAUPTPROGRAMM
# ============================================================

def main() -> int:
    if len(sys.argv) > 1 and sys.argv[1].lower() == "github":
        return github_hochladen()

    log.setLevel(logging.WARNING)   # Selbsttest ohne Log-Ausgaben
    selbsttest()
    log.setLevel(logging.INFO)

    if len(sys.argv) > 1:
        datei = Path(sys.argv[1])
    else:
        if not BEISPIEL_DATEI.exists():
            beispieldaten_erzeugen(BEISPIEL_DATEI)
        datei = BEISPIEL_DATEI

    try:
        df = datei_laden(datei)
    except DateiFehler as e:
        log.error(e)
        return 1

    sauber, fehler = daten_pruefen(df)

    print("\n=== Gefundene Fehler ===")
    print("Keine Fehler gefunden." if fehler.empty else fehler.to_string(index=False))

    if sauber.empty:
        print("\nKeine gültigen Zeilen – keine Auswertung möglich.")
        return 1

    stats = statistiken_berechnen(sauber)

    print("\n=== Übersicht ===")
    print(stats["Übersicht"].to_string(index=False, header=False))

    titel = {"Kunden": "Kunde", "Produkte": "Produkt", "Regionen": "Region", "Monate": "Monat"}
    for name, einzahl in titel.items():
        tabelle = stats[name].copy()
        tabelle["Umsatz"] = tabelle["Umsatz"].map(betrag_formatieren)
        print(f"\n=== Umsatz pro {einzahl} ===")
        print(tabelle.to_string(index=False))

    print()
    diagramme = diagramme_erstellen(stats, ERGEBNIS_ORDNER)
    excel_auswertung_speichern(stats, fehler, ERGEBNIS_ORDNER / "auswertung.xlsx")

    try:
        pdf = pdf_bericht_erstellen(stats, fehler, diagramme, datei.name, ERGEBNIS_ORDNER / "bericht.pdf")
    except ImportError:
        print("\nPDF übersprungen: bitte einmal 'pip3 install reportlab' im Terminal ausführen.")
        return 1

    github_ordner_vorbereiten(diagramme, pdf)

    print(f"\nFertig. Ergebnisse im Ordner: {ERGEBNIS_ORDNER}")
    print("Für GitHub: python3 report_automation.py github")
    return 0


if __name__ == "__main__":
    main()
