# Telekom KPI Dashboard (Excel)

Ein Excel-Dashboard, das die wichtigsten Kennzahlen (KPIs) eines
Telekommunikationsnetzes auf einer Seite zeigt – mit Formeln, die sich
**automatisch aktualisieren**, wenn sich die Daten ändern.

![Dashboard](screenshots/dashboard.png)

## Was zeigt das Dashboard?

- **Anschlüsse gesamt:** 30
- **Aktiv:** 19 · **Störung:** 3 · **Geplant:** 5
- **Durchschnittliche Bandbreite:** 637 Mbit/s
- **Störungsquote:** 10,0 % (wird rot markiert, wenn sie über 10 % steigt)
- Anschlüsse pro Stadt (Duisburg, Düsseldorf, Essen, Oberhausen, Mülheim)
- Anschlüsse pro Technologie (Glasfaser, DSL, Mobilfunk, Kabel)
- Durchschnittliche Bandbreite pro Stadt
- Balkendiagramm und Kreisdiagramm

## Wie funktioniert es?

Die Arbeitsmappe hat zwei Blätter:

1. **Daten** – die Rohdaten: 30 Anschlüsse mit Stadt, Technologie,
   Status und Bandbreite. Hier wird eingetragen und geändert.
2. **Dashboard** – alle Zahlen sind **Formeln**, keine eingetippten Werte.

Beispiele (deutsche Excel-Schreibweise):

| Kennzahl | Formel | Bedeutung |
|---|---|---|
| Aktive Anschlüsse | `=ZÄHLENWENN(Daten!D2:D31;"Aktiv")` | Zählt, wie oft „Aktiv“ im Status steht |
| Anschlüsse pro Stadt | `=ZÄHLENWENN(Daten!B2:B31;"Duisburg")` | Zählt die Anschlüsse in Duisburg |
| Ø Bandbreite | `=MITTELWERT(Daten!E2:E31)` | Durchschnitt aller Bandbreiten |
| Ø Bandbreite pro Stadt | `=MITTELWERTWENN(Daten!B2:B31;"Duisburg";Daten!E2:E31)` | Durchschnitt nur für Duisburg |
| Störungsquote | `=ZÄHLENWENN(Daten!D2:D31;"Störung")/ANZAHL2(Daten!A2:A31)` | Störungen geteilt durch alle Anschlüsse |

Dazu kommen **bedingte Formatierung** (Störungsquote wird rot, wenn sie
über 10 % liegt), **Filter** auf dem Datenblatt und **Diagramme**, die mit
den Tabellen verbunden sind.

**Ausprobieren:** Im Blatt „Daten“ einen Status von „Aktiv“ auf „Störung“
ändern – alle KPIs und Diagramme auf dem Dashboard ändern sich sofort mit.

Eine einfache Erklärung aller Formeln steht in
[`docs/formeln-erklaert.md`](docs/formeln-erklaert.md).

## Technologien

Microsoft Excel (Formeln: ZÄHLENWENN/COUNTIF, MITTELWERTWENN/AVERAGEIF,
bedingte Formatierung, Diagramme, Filter), Git/GitHub.
Die Arbeitsmappe kann mit `build_dashboard.py` (Python + openpyxl) neu
erzeugt werden.

## Hintergrund

Entstanden als Lernprojekt im Masterstudium Nachrichtentechnik
(Universität Duisburg-Essen), mit Bezug zu Telekommunikation,
Netzbetrieb und technischer Dokumentation.
