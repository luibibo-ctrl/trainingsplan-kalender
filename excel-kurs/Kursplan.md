# Excel für Consulting und Marketing: Kursplan

Selbstlernkurs ohne Videos. Jedes Modul ist eine einzelne Excel-Datei, die alles enthält: Fallbeschreibung, Aufgaben, Übungsdaten, Tipps zum Aufdecken, automatische Prüfung und eine ausgeblendete Musterlösung. Jedes Modul ist ein kleines Kundenprojekt: Am Anfang steht eine Frage des Kunden, am Ende eine Empfehlung mit Zahlen.

## So funktioniert jede Moduldatei

| Blatt | Inhalt |
|---|---|
| Start | Fall, Lernziele, Zeitbedarf, Fortschrittsanzeige |
| Aufgaben | Alle Aufgaben der Reihe nach, mit Tipp als Notiz (Maus drüber) und Status („offen“, „✗ prüfen“, „✓ richtig“) |
| Arbeitsblätter | Rohdaten und gelbe Eingabezellen |
| Spickzettel | Die Formeln des Moduls auf Deutsch und Englisch, dazu Tastenkürzel |
| L_… (ausgeblendet) | Musterlösung mit allen Formeln und einer Musterantwort für die Textaufgaben |

Regeln für dich: Erst selbst versuchen, nach 10 Minuten Stillstand den Tipp lesen, die Lösung erst am Ende ansehen. Wenn du hängst, schick mir die Datei oder beschreib das Problem, dann erkläre ich es dir direkt.

## Module

### Modul 1: Kampagnendaten bereinigen und auswerten (fertig)
Fall: Ein Onlineshop schickt einen zusammenkopierten Export aus Google Ads, Meta, LinkedIn und Newsletter. Frage: Welche Kanäle lohnen sich, wohin mit dem Budget?
Inhalte: Text-Datum in echtes Datum umwandeln, Kanalnamen über eine Mapping-Tabelle vereinheitlichen, Kosten-Text in Zahlen, CTR, CPC, Conversion Rate, CPA, ROAS, SUMMEWENNS, Pivot als Gegenprobe, Budget-Verschiebung als Szenario, Empfehlung schreiben.
Datei: `Modul_01_Kampagnen-Reporting.xlsx`

### Modul 2: Daten zusammenführen und Lücken finden
Fall: CRM-Export (Leads mit Quelle), Shop-Export (Bestellungen) und eine Kundenliste sollen verbunden werden. Frage: Aus welchem Kanal kommen die Leads, die wirklich kaufen?
Inhalte: XVERWEIS und INDEX/VERGLEICH, Listen abgleichen (wer fehlt wo), Duplikate erkennen, Lead-to-Customer-Rate je Kanal, WENNFEHLER und typische #NV-Ursachen.

### Modul 3: Kundenanalyse mit Pivot
Fall: Transaktionsdaten eines Shops über 2 Jahre. Frage: Wer sind die wertvollsten Kunden, und wie viele kaufen ein zweites Mal?
Inhalte: Pivot mit Gruppierung nach Monat und Quartal, Datenschnitte, ABC-Analyse (20 % der Kunden, 80 % des Umsatzes?), RFM-Segmentierung (Recency, Frequency, Monetary), einfache Kohortenanalyse (Wiederkaufrate nach Erstkaufmonat), Customer Lifetime Value grob schätzen.

### Modul 4: Umfragen auswerten
Fall: Kundenbefragung mit 400 Antworten aus einem Umfrage-Tool. Frage: Wie zufrieden sind die Kunden, und was treibt Weiterempfehlung?
Inhalte: Daten aus Umfrage-Exporten umbauen, Likert-Skalen auswerten, NPS berechnen, Kreuztabellen (Zufriedenheit nach Kundengruppe), Freitext-Antworten mit Stichwortsuche kategorisieren (ZÄHLENWENNS mit Platzhaltern, SUCHEN), Ergebnisse für Folien aufbereiten.

### Modul 5: Marktgröße und Business Case
Fall: Ein Start-up will mit einer App für Hundebesitzer in den DACH-Markt. Frage: Wie groß ist der Markt, und ab wann trägt sich das Geschäft?
Inhalte: TAM/SAM/SOM top-down und bottom-up, Annahmen-Blatt getrennt von der Rechnung, Farbcodes (blaue Eingaben, schwarze Formeln), Umsatzplanung über 5 Jahre, Break-even, Plausibilitätschecks. Jede Annahme bekommt eine Quelle oder wird als Schätzung markiert.

### Modul 6: Szenarien und Sensitivitäten
Fall: Der Business Case aus Modul 5 wird dem Investor vorgestellt. Frage: Was passiert, wenn die Annahmen nicht eintreffen?
Inhalte: Best/Base/Worst mit einem Szenario-Schalter (WAHL oder XVERWEIS), Datentabelle (Was-wäre-wenn-Analyse), Zielwertsuche („Wie viele Nutzer brauchen wir für Break-even?“), Tornado-Diagramm: Welche Annahme hat den größten Hebel?

### Modul 7: Entscheidungen strukturieren
Fall: Ein Kunde muss sich zwischen fünf Marketing-Agenturen entscheiden und will außerdem drei neue Ländermärkte priorisieren.
Inhalte: Nutzwertanalyse mit Gewichtung, Scoring-Modell mit Schwellenwerten, Prüfung, ob sich das Ergebnis bei anderen Gewichten dreht, Wettbewerbs-Benchmarking (Preise, Features, Bewertungen), bedingte Formatierung als Heatmap.

### Modul 8: Pricing, Funnel und A/B-Tests
Fall: Ein SaaS-Anbieter überlegt Preiserhöhung und Rabattaktion und hat zwei Landingpages getestet.
Inhalte: Funnel-Analyse (Besucher bis Kunde, wo geht am meisten verloren), Rabattwirkung auf Marge („Wie viel mehr müssen wir verkaufen, um 20 % Rabatt auszugleichen?“), Preis-Absatz-Szenarien, A/B-Test auswerten inklusive Signifikanz mit einer fertigen Formel, Marketingbudget auf Kanäle verteilen.

### Modul 9: Power Query, wiederkehrende Reports automatisieren
Fall: Der Kunde aus Modul 1 schickt jetzt jede Woche einen neuen Export. Frage: Wie wird das Reporting zum Knopfdruck?
Inhalte: Ordner mit vielen CSV-Dateien automatisch zusammenführen, die Bereinigung aus Modul 1 einmal in Power Query bauen, Entpivotieren, Abfragen zusammenführen, Aktualisieren. Danach dauert der Wochenreport 1 Minute statt 1 Stunde.

### Modul 10: Charts und Dashboard für Folien
Fall: Die Ergebnisse aus den Modulen 1 bis 3 sollen in eine Präsentation für die Geschäftsführung.
Inhalte: Das passende Diagramm zur Aussage, Titel mit Aussage statt Beschreibung, Wasserfall-Diagramm (Umsatzbrücke Vorjahr zu Jahr), sortierte Balken, Kombi-Diagramm Ist/Plan, KPI-Dashboard auf einer Seite mit Datenschnitten, Diagramme sauber nach PowerPoint bringen (als Bild oder verknüpft).

### Modul 11: Abschlussfall
Fall: Ein Onlinehändler meldet: „Unser Umsatz wächst, aber der Gewinn sinkt. Warum?“ Du bekommst mehrere unordentliche Exporte (Bestellungen, Marketingkosten, Retouren, Produktstamm).
Aufgabe: Ursache finden, quantifizieren und drei Folien-Diagramme plus eine Empfehlung in 5 Sätzen liefern. Ohne Aufgabenliste, nur mit der Fragestellung, wie in einem echten Projekt.

## Begleitend in allen Modulen

Arbeitsweise, wie sie in Beratungen üblich ist: möglichst mit Tastatur statt Maus arbeiten, Eingaben, Rechnung und Ergebnis auf getrennten Blättern, keine fest eingetippten Zahlen in Formeln, Summenkontrollen, saubere Übergabe an Kollegen oder Kunden. Ab Modul 3 gibt es pro Modul zusätzlich eine Aufgabe, in der du eine Formel von einer KI (Copilot, ChatGPT, Claude) erzeugen lässt und prüfst, ob sie stimmt.

## Zeitplan

Pro Modul etwa 2 bis 4 Stunden. Bei zwei Modulen pro Woche bist du nach rund 6 Wochen durch. Module 1 bis 4 und 10 sind der Kern für Marketing-Aufgaben, Module 5 bis 8 für Strategie- und Consulting-Fälle, Modul 9 spart im Alltag am meisten Zeit.
