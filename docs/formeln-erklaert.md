# Formeln einfach erklärt

## Die Idee

Ein **KPI** ist eine wichtige Zahl (z. B. „Wie viele Anschlüsse sind
gestört?“). Ein **Dashboard** zeigt alle wichtigen Zahlen auf einer Seite,
wie die Anzeigen im Auto.

Wichtig: Die Zahlen werden nicht eingetippt. Sie sind **Formeln**.
Ändert sich die Datentabelle, ändern sich alle Zahlen automatisch.

## Die Formeln

### Zählen mit Bedingung: ZÄHLENWENN (COUNTIF)

```
=ZÄHLENWENN(Daten!D2:D31;"Aktiv")
```

„Excel, schaue in der Status-Spalte (D) und zähle, wie oft dort
‚Aktiv‘ steht.“ Ergebnis hier: 19.

Gleiche Idee für Städte und Technologien, z. B.:

```
=ZÄHLENWENN(Daten!B2:B31;"Duisburg")
```

### Durchschnitt: MITTELWERT (AVERAGE)

```
=MITTELWERT(Daten!E2:E31)
```

Durchschnitt aller Bandbreiten. Ergebnis hier: ca. 637 Mbit/s.

### Durchschnitt mit Bedingung: MITTELWERTWENN (AVERAGEIF)

```
=MITTELWERTWENN(Daten!B2:B31;"Duisburg";Daten!E2:E31)
```

„Nimm nur die Zeilen mit Stadt = Duisburg und bilde den Durchschnitt
ihrer Bandbreiten.“

### Quote (Prozent)

```
=ZÄHLENWENN(Daten!D2:D31;"Störung")/ANZAHL2(Daten!A2:A31)
```

Störungen (3) geteilt durch alle Anschlüsse (30) = 10,0 %.

### Bedingte Formatierung

Die Störungsquote wird automatisch **rot**, wenn sie über 10 % liegt.
So sieht man Probleme sofort, ohne die Zahl lesen zu müssen.

## 30-Sekunden-Erklärung für ein Interview

„Ich habe ein Excel-Dashboard für ein Telekommunikationsnetz gebaut.
Es zeigt auf einer Seite die wichtigsten Kennzahlen: aktive und gestörte
Anschlüsse, durchschnittliche Bandbreite und Störungsquote, dazu
Auswertungen pro Stadt und Technologie mit Diagrammen. Alle Werte sind
Formeln wie ZÄHLENWENN und MITTELWERTWENN, deshalb aktualisiert sich das
Dashboard automatisch, wenn sich die Daten ändern.“
