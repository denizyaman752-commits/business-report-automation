# Business Report Automation

Automatisiert wiederkehrende Verkaufsberichte. Das Programm liest eine Excel- oder CSV-Datei ein, prüft jede Zeile, meldet Fehler mit der Excel-Zeilennummer und erstellt Statistiken, Diagramme, eine Excel-Auswertung und einen fertigen PDF-Bericht.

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
