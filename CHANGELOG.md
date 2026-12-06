# Änderungen

Alle Versionen der Dotationslisten-App. Die Downloads stehen auf der jeweiligen Release-Seite.
Beim Aktualisieren bleiben die Daten erhalten.

## 1.2.6 – 06.12.2026

- **Vorgänge löschen.** Im Vorgang unten „Vorgang löschen“, auf der Übersicht mehrere anhaken und
  „Löschen“. Gelöschte Vorgänge kommen mit ihrer Excel in den Ordner „papierkorb“ im Datenordner
  und lassen sich von dort zurückholen. Ein Scan, von dem kein Vorgang mehr übrig ist, kann neu
  eingelesen werden.
- **Umschalter „Abrechnungsjahr“** oben in der Leiste. Die Übersicht, „Fehlende Unterschriften“ und
  „Excel erzeugen“ beziehen sich dann nur auf dieses Jahr, nach dem Veranstaltungsbeginn. Vorgänge
  ohne Datum stehen in jedem Jahr, bis sie eins haben. Die App merkt sich die Wahl.

## 1.2.5 – 06.12.2026

- **DLRG-Logo und Hinweistexte wieder in der Excel.** Das Logo oben rechts in der Kopfzeile und die
  Textkästen der Vorlage fehlten in den erzeugten Dateien. Dazu gehören der Hinweis zur
  Veranstaltungsart und „(je 12€)“ und „(je 7€)“ beim Tagegeld. Die App liest das Logo jetzt aus
  der Original-Vorlage und setzt beides beim Erzeugen wieder ein. Schon erzeugte Dateien bekommen
  es mit „Alle neu erzeugen“.

## 1.2.4 – 06.12.2026

- **Vorgänge sortieren.** Die Übersicht hat eine eigene Spalte „Beginn“ (Veranstaltungsbeginn). Ein Klick
  auf eine Spaltenüberschrift sortiert nach Beginn, Veranstaltung, Eingang, Seiten oder Stand, ein zweiter dreht
  die Reihenfolge um. Die App merkt sich die Wahl.
- **Reiter „Fehlende Unterschriften“.** Er listet alle Personen, die auf einer Teilnehmerliste noch nicht
  unterschrieben haben, mit den Veranstaltungen und einem Link zur Liste. Die Liste lässt sich drucken.

## 1.2.3 – 03.12.2026

- **Seiten verschieben.** Eine Seite, die im falschen Vorgang gelandet ist, lässt sich in einen
  anderen oder einen neuen Vorgang verschieben. Das geht auf Wunsch mit allen folgenden Seiten,
  so lässt sich ein falsch getrennter Stapel ab dieser Seite abtrennen. Erkannte und geprüfte
  Werte wandern mit. Vorgänge aus demselben Scan stehen in der Auswahl oben. Ein Vorgang ohne
  Seiten wird entfernt.
- **Reiter „Hilfe“** mit einer Schritt-für-Schritt-Anleitung von der Einrichtung bis zum
  Verwendungsnachweis und häufigen Fragen.
- **Ganzer Stapel in einem PDF.** Die Hilfe und die Startseite erklären jetzt deutlicher, wie
  so ein Stapel aufgebaut sein muss. Jede Veranstaltung beginnt mit ihrem Abrechnungsbogen, ihre
  übrigen Blätter folgen direkt dahinter.
- Diese Änderungsliste (CHANGELOG.md).
- **Unterschriften auf der Teilnehmerliste.** Jede Zeile hat ein Häkchen „unterschrieben“. Beim
  Einlesen erkennt die App selbst, in welchen Zeilen das Feld „Unterschrift“ ausgefüllt ist. Auf
  der Seite steht „4 von 8 unterschrieben – 4 fehlen“ mit den Namen, die noch fehlen, in der
  Vorgangsliste kurz „4/8 unterschrieben“. Schon erkannte Scans werden einmal nachträglich
  ausgewertet. Aus Excel importierte Vorgänge zeigen nichts an, bis jemand Häkchen setzt.
- **Verwendungsnachweis: keine doppelten Zeilen mehr.** Steht eine Veranstaltung schon von Hand
  im hochgeladenen Kostenblatt, ersetzt der Vorgang jetzt diese Zeile. Bisher galt eine Zeile
  nur bei exakt gleichem Datum und Thema als „schon vorhanden“. Schon ein Tippfehler im Thema oder
  ein anderer Tag führten deshalb zu einer zweiten Zeile, und die Summen stimmten nicht mehr.
  Die App schlägt die passende Zeile anhand von Datum, Thema und Betrag vor und zeigt die
  Abweichungen darunter an. Unter „Kostenblatt“ lässt sich die Zuordnung ändern. Zwei Vorgänge
  mit gleichem Datum und Thema werden beide eingetragen und als „doppelt?“ markiert, statt dass
  einer stillschweigend wegfällt.

## 1.2.2 – 26.11.2026

- Eigener Reiter **„Raum- & Verwaltungskosten“**. Er zeigt eine Übersicht: Räume für die
  Verwaltung, weitere Verwaltungskosten, Verwaltung insgesamt, Anteil an der Zuwendung und
  Schulungsräume. Darunter steht der Editor für die Raumkosten.
- **„🐞 Fehler melden“** steht unten auf jeder Seite und im Menü des Symbols. Version und
  Betriebssystem sind im Formular schon eingetragen.

## 1.2.1 – 26.11.2026

- **Raumkosten in der App bearbeiten.** Die App liest Gebäude und Räume aus dem Blatt
  „Raumkosten“ des Verwendungsnachweises und zeigt die KatS-Kosten je Raum. Sie lassen sich
  ändern. Die Änderungen gehen in die neu erzeugte Datei, die hochgeladene bleibt unverändert.
- Die App meldet fehlende Nutzungsarten und Gesamtflächen, Anteile über 100 % und Eingaben, die
  keine Zahl sind.

## 1.2.0 – 25.11.2026

- **Handschrifterkennung eingebaut.** Ollama muss nicht mehr separat installiert werden.
  - Mac: Apple-Chip, macOS 14 oder neuer.
  - Windows: Nvidia (CUDA 12), Vulkan oder nur Prozessor.
- **Import korrigiert.** Eine importierte Excel gilt als fertige Excel des Vorgangs. Die Werte
  werden genau so übernommen, wie sie in der Datei stehen. Dieselbe Datei wird nur einmal
  importiert.
- Ausführlichere Anleitungen. Docker entfällt, es gibt nur noch die Mac- und die Windows-App.

## 1.1.0 – 23.11.2026

- Hinweis in der App, wenn es eine neue Version gibt (Abfrage einmal am Tag).

## 1.0.0 – 23.11.2026

- Erste Version:
  - Scans einlesen und Seiten den Blättern zuordnen.
  - Handschrift erkennen.
  - Prüfen mit Scan und Eingabefeldern nebeneinander.
  - Excel nach der Vorlage erzeugen.
  - Excel-Abrechnungen importieren.
  - Verwendungsnachweis.
