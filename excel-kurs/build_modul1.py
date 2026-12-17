"""Baut Modul 1 des Excel-Kurses: Kampagnen-Reporting (Consulting/Marketing)."""
import random
import sys
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1]
TESTMODE = len(sys.argv) > 2 and sys.argv[2] == "test"  # füllt Nutzerzellen mit Lösungen

random.seed(7)
FN = "Arial"


def f(**kw):
    return Font(name=FN, **kw)


YELLOW = PatternFill("solid", fgColor="FFF2CC")
GREY = PatternFill("solid", fgColor="E7E6E6")
DARK = PatternFill("solid", fgColor="1F3864")
LIGHTBLUE = PatternFill("solid", fgColor="DDEBF7")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------------------------------------------------------- Daten erzeugen
CHANNEL_VARIANTS = {
    "Google Ads": ["Google Ads", "google ads", "Google Ads ", "GoogleAds", "Google"],
    "Meta": ["Meta", "facebook", "Facebook Ads", "Meta Ads ", "Instagram"],
    "LinkedIn": ["LinkedIn", "Linkedin Ads", "linkedin", "LinkedIn "],
    "Newsletter": ["Newsletter", "E-Mail", "email", "Newsletter "],
}
MAPPING = [
    ("google ads", "Google Ads"), ("googleads", "Google Ads"), ("google", "Google Ads"),
    ("meta", "Meta"), ("meta ads", "Meta"), ("facebook", "Meta"), ("facebook ads", "Meta"),
    ("instagram", "Meta"), ("linkedin", "LinkedIn"), ("linkedin ads", "LinkedIn"),
    ("newsletter", "Newsletter"), ("e-mail", "Newsletter"), ("email", "Newsletter"),
]
CAMPAIGNS = [
    # Kanal, Kampagne, Impr-Spanne, CTR, CPC, CVR, Warenkorb, Datumsformat
    ("Google Ads", "Search_Brand", (1800, 2600), 0.085, 0.42, 0.085, 88, "iso"),
    ("Google Ads", "Search_Generic", (8000, 12000), 0.031, 1.15, 0.028, 82, "iso"),
    ("Meta", "Retargeting", (12000, 18000), 0.013, 0.58, 0.042, 76, "de"),
    ("Meta", "Prospecting_Video", (35000, 48000), 0.0075, 0.72, 0.011, 71, "de"),
    ("LinkedIn", "B2B_Leadgen", (2500, 3800), 0.0065, 6.8, 0.03, 420, "de"),
]
CAMPAIGN_NAMES = [c[1] for c in CAMPAIGNS] + ["Newsletter_Woche"]
CAMPAIGN_CHANNEL = {c[1]: c[0] for c in CAMPAIGNS} | {"Newsletter_Woche": "Newsletter"}


def noise(a=0.85, b=1.15):
    return random.uniform(a, b)


def eur_text(x):
    s = f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + " €"


def fmt_date(d, kind):
    return d.strftime("%Y-%m-%d") if kind == "iso" else d.strftime("%d.%m.%Y")


rows = []
d = date(2026, 10, 1)
while d <= date(2026, 11, 30):
    day_rows = []
    black_week = date(2026, 11, 20) <= d <= date(2026, 11, 30)
    for ch, camp, (lo, hi), ctr, cpc, cvr, aov, kind in CAMPAIGNS:
        boost = 1.0
        if black_week and ch in ("Google Ads", "Meta"):
            boost = 1.4
        impr = int(random.randint(lo, hi) * boost)
        clicks = max(1, round(impr * ctr * noise()))
        cost = round(clicks * cpc * noise(0.9, 1.1), 2)
        conv_rate = cvr * (1.2 if boost > 1 else 1.0)
        conv = sum(1 for _ in range(clicks) if random.random() < conv_rate)
        rev = round(sum(aov * noise(0.6, 1.5) for _ in range(conv)), 2)
        day_rows.append([fmt_date(d, kind), random.choice(CHANNEL_VARIANTS[ch]), camp,
                         impr, clicks, eur_text(cost), conv, rev])
    if d.weekday() == 1:  # Newsletter jeden Dienstag
        sends = random.randint(11000, 12500)
        clicks = round(sends * 0.032 * noise())
        conv = sum(1 for _ in range(clicks) if random.random() < 0.05)
        rev = round(sum(79 * noise(0.6, 1.5) for _ in range(conv)), 2)
        day_rows.append([fmt_date(d, "iso"), random.choice(CHANNEL_VARIANTS["Newsletter"]),
                         "Newsletter_Woche", sends, clicks, eur_text(45.0), conv, rev])
    random.shuffle(day_rows)
    rows.extend(day_rows)
    d += timedelta(days=1)

N = len(rows)
FIRST, LAST = 2, N + 1


def rng(sheet, col):
    return f"{sheet}!${col}${FIRST}:${col}${LAST}"


wb = Workbook()

# ---------------------------------------------------------------- Hilfsfunktionen


def header(ws, row, values, fill=DARK, color="FFFFFF", start_col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=start_col + i, value=v)
        c.font = f(bold=True, color=color)
        c.fill = fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.border = BOX


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = f(bold=True, size=16, color="1F3864")
    if sub:
        ws["A2"] = sub
        ws["A2"].font = f(italic=True, color="595959")


def status_format(ws, ref):
    ws.conditional_formatting.add(ref, FormulaRule(
        formula=[f'LEFT({ref.split(":")[0].replace("$", "")},1)="✓"'], fill=GREEN_FILL))
    ws.conditional_formatting.add(ref, FormulaRule(
        formula=[f'LEFT({ref.split(":")[0].replace("$", "")},1)="✗"'], fill=RED_FILL))


def tip(cell, text):
    cell.value = "Tipp (Maus drüber)"
    cell.font = f(color="7F7F7F", italic=True)
    cm = Comment(text, "Kurs")
    cm.width, cm.height = 420, 220
    cell.comment = cm


def set_all_fonts(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != FN:
                old = c.font
                c.font = Font(name=FN, bold=old.bold, italic=old.italic, size=old.size,
                              color=old.color)


# ================================================================ Blatt Start
ws = wb.active
ws.title = "Start"
title(ws, "Modul 1: Kampagnendaten bereinigen und auswerten",
      "Excel für Consulting und Marketing · Selbstlernkurs ohne Videos")
ws.column_dimensions["A"].width = 4
ws.column_dimensions["B"].width = 95
for _src, _dst in (("A1", "B1"), ("A2", "B2")):
    ws[_dst].value, ws[_dst].font = ws[_src].value, ws[_src].font.copy()
    ws[_src].value = None
lines = [
    ("Die Situation", True),
    ("Du arbeitest für eine Beratung. Euer Kunde, ein Onlineshop für Outdoor-Ausrüstung, hat dir die "
     "Kampagnendaten von Oktober und November 2026 geschickt: ein Export aus Google Ads, Meta, "
     "LinkedIn und dem Newsletter-Tool, zusammenkopiert in eine Liste. Die Geschäftsführerin fragt: "
     "\"Welche Kanäle lohnen sich, und wohin sollen wir im Dezember Budget verschieben?\"", False),
    ("Die Daten sind so, wie Exporte in echt aussehen: Datumsangaben in zwei Formaten, Kanalnamen "
     "mal so, mal so geschrieben, Kosten als Text mit Euro-Zeichen. Bevor du rechnen kannst, musst du "
     "aufräumen. Das ist in Projekten meistens die Hälfte der Arbeit.", False),
    ("", False),
    ("So arbeitest du mit dieser Datei", True),
    ("1. Öffne das Blatt \"Aufgaben\". Dort stehen alle Aufgaben der Reihe nach.", False),
    ("2. Gelbe Zellen sind deine Eingabezellen. Blaue Schrift sind Annahmen, die du ändern darfst. "
     "Alles andere bitte nicht überschreiben.", False),
    ("3. Neben jeder Aufgabe steht ein Tipp. Fahr erst mit der Maus darüber, wenn du 10 Minuten "
     "nicht weiterkommst.", False),
    ("4. Die Spalte \"Status\" prüft deine Lösung automatisch: \"offen\", \"✗ prüfen\" oder "
     "\"✓ richtig\".", False),
    ("5. Die Musterlösung steckt in ausgeblendeten Blättern (L_Daten, L_Auswertung, L_Empfehlung). "
     "Einblenden: Rechtsklick auf ein Blattregister > Einblenden. Erst reinschauen, wenn du fertig "
     "bist oder komplett feststeckst.", False),
    ("6. Formeln, die du brauchst, stehen im Blatt \"Spickzettel\".", False),
    ("", False),
    ("Lernziele", True),
    ("Exporte aus verschiedenen Tools bereinigen (Datum, Text, Zahlen) · Begriffe vereinheitlichen "
     "mit einer Zuordnungstabelle · Marketing-KPIs richtig berechnen (CTR, CPC, Conversion Rate, "
     "CPA, ROAS) · Auswertungen mit SUMMEWENNS und Pivot · aus Zahlen eine Empfehlung ableiten, "
     "wie man sie einem Kunden präsentiert.", False),
    ("", False),
    ("Voraussetzungen und Zeitbedarf", True),
    ("Excel 365 oder 2021 (Windows oder Mac), deutsche Oberfläche. Grundlagen wie Zellbezüge und "
     "einfache Formeln solltest du kennen. Zeitbedarf: etwa 2 bis 3 Stunden.", False),
    ("", False),
    ("Dein Fortschritt", True),
]
r = 4
for text, bold in lines:
    c = ws.cell(row=r, column=2, value=text)
    c.font = f(bold=bold, size=12 if bold else 11, color="1F3864" if bold else "000000")
    c.alignment = WRAP
    r += 1
PROGRESS_ROW = r
# Formel wird nach dem Aufgabenblatt gesetzt

# ================================================================ Blatt Aufgaben
wa = wb.create_sheet("Aufgaben")
title(wa, "Aufgaben", "Arbeite von oben nach unten. Status aktualisiert sich automatisch.")
for col, w in zip("ABCDE", (7, 80, 16, 16, 18)):
    wa.column_dimensions[col].width = w
header(wa, 4, ["Nr.", "Aufgabe", "Wo?", "Tipp", "Status"])

D = "Daten"
LD = "L_Daten"


def check_exact(col):
    u, s = rng(D, col), rng(LD, col)
    return (f'=IFERROR(IF(COUNTA({u})=0,"offen",IF(SUMPRODUCT(--({u}={s}))=ROWS({u}),'
            f'"✓ richtig","✗ "&(ROWS({u})-SUMPRODUCT(--({u}={s})))&" Zeilen falsch")),"✗ prüfen")')


def check_sum(col):
    u, s = rng(D, col), rng(LD, col)
    return (f'=IFERROR(IF(COUNT({u})=0,"offen",IF(AND(COUNT({u})=COUNT({s}),'
            f'ABS(SUM({u})-SUM({s}))<=0.0001*ABS(SUM({s}))+0.01),"✓ richtig","✗ prüfen")),"✗ prüfen")')


def check_block(sheet, ref, n):
    return (f'=IF(COUNTIF({sheet}!{ref},"✓ richtig")={n},"✓ richtig",'
            f'IF(COUNTIF({sheet}!{ref},"offen")={n},"offen","✗ prüfen"))')


tasks = [
    ("section", "Teil 1: Aufräumen (Blatt Daten, Spalten J bis M)"),
    ("1.1", "Spalte A enthält das Datum als Text, und zwar in zwei Formaten: \"2026-10-01\" "
     "(Google, Newsletter) und \"01.10.2026\" (Meta, LinkedIn). Erzeuge in Spalte J ein echtes "
     "Excel-Datum. Kontrolle: Wenn du die Zelle als Zahl formatierst, steht dort etwa 46296.",
     "Daten!J", "Prüfe mit WENN, welches Format vorliegt: Beim ISO-Format steht an Position 5 ein "
     "Bindestrich, also TEIL(A2;5;1)=\"-\".\n\nDann baust du das Datum mit DATUM(Jahr;Monat;Tag) "
     "zusammen. Die Teile holst du mit LINKS, TEIL und RECHTS.\n\nISO: DATUM(LINKS(A2;4);TEIL(A2;6;2);"
     "TEIL(A2;9;2))\nDeutsch: DATUM(RECHTS(A2;4);TEIL(A2;4;2);LINKS(A2;2))",
     check_exact("J")),
    ("1.2", "Spalte B enthält den Kanal in vielen Schreibweisen (\"facebook\", \"Meta Ads \", "
     "\"Instagram\" …). Schreibe in Spalte K den einheitlichen Kanalnamen: Google Ads, Meta, "
     "LinkedIn oder Newsletter. Nutze dafür die Zuordnungstabelle im Blatt \"Mapping\".",
     "Daten!K", "XVERWEIS sucht einen Wert in einer Liste und gibt den Wert aus der Nachbarspalte "
     "zurück:\n=XVERWEIS(GLÄTTEN(B2);Mapping!$A$2:$A$14;Mapping!$B$2:$B$14)\n\nGLÄTTEN entfernt "
     "Leerzeichen am Anfang und Ende. Ohne GLÄTTEN findet Excel \"Meta Ads \" nicht. "
     "Groß- und Kleinschreibung ist XVERWEIS egal.\n\nDie $-Zeichen sorgen dafür, dass der "
     "Bereich beim Runterziehen fest bleibt (Taste F4).", check_exact("K")),
    ("1.3", "Spalte F enthält die Kosten als Text, z. B. \"87,40 €\". Damit kann Excel nicht "
     "rechnen. Wandle sie in Spalte L in eine Zahl um.", "Daten!L",
     "Variante 1 (am robustesten):\n=ZAHLENWERT(WECHSELN(F2;\" €\";\"\");\",\";\".\")\n"
     "ZAHLENWERT(Text; Dezimaltrennzeichen; Tausendertrennzeichen) funktioniert unabhängig von den "
     "Ländereinstellungen.\n\nVariante 2 ohne Formel: Spalte kopieren, Strg+H, \" €\" durch nichts "
     "ersetzen. Dann sollte Excel die Werte als Zahl erkennen.", check_sum("L")),
    ("1.4", "Schreibe in Spalte M die Monatsnummer (10 oder 11). Die brauchst du später für die "
     "Monatsauswertung.", "Daten!M", "=MONAT(J2)", check_exact("M")),
    ("1.5", "Wandle den Bereich in eine intelligente Tabelle um (in die Daten klicken, Strg+T, "
     "Haken bei \"Tabelle hat Überschriften\"). Das wird nicht automatisch geprüft, ist in der Praxis "
     "aber Pflicht: Formeln ziehen sich selbst nach unten, neue Zeilen werden in Auswertungen "
     "mitgenommen.", "Daten", "Nach Strg+T: Tabellentools > Tabellenname oben links, z. B. "
     "\"tblKampagnen\". Formeln sehen dann so aus: =[@Klicks]/[@Impressionen]. Die Prüfung in "
     "dieser Datei funktioniert weiterhin.", None),
    ("section", "Teil 2: KPIs pro Zeile (Blatt Daten, Spalten N bis R)"),
    ("2.1", "CTR (Click-Through-Rate) = Klicks / Impressionen. Spalte N, Format Prozent.",
     "Daten!N", "=E2/D2\nMit Strg+Umschalt+5 formatierst du als Prozent.", check_sum("N")),
    ("2.2", "CPC (Kosten pro Klick) = Kosten / Klicks. Spalte O. Nimm die bereinigten Kosten aus L!",
     "Daten!O", "=L2/E2", check_sum("O")),
    ("2.3", "Conversion Rate = Conversions / Klicks. Spalte P.", "Daten!P", "=G2/E2",
     check_sum("P")),
    ("2.4", "CPA (Kosten pro Conversion) = Kosten / Conversions. Spalte Q. Achtung: An manchen Tagen "
     "gibt es 0 Conversions. Dann soll die Zelle leer bleiben (\"\"), nicht 0 und kein Fehler.",
     "Daten!Q", "=WENN(G2=0;\"\";L2/G2)\n\nWarum nicht 0? Ein CPA von 0 € hieße \"Conversions "
     "kosten nichts\". Das wäre falsch und würde jeden Durchschnitt verfälschen.", check_sum("Q")),
    ("2.5", "ROAS (Return on Ad Spend) = Umsatz / Kosten. Spalte R. Ein ROAS von 4 heißt: "
     "Jeder Euro Werbung bringt 4 € Umsatz.", "Daten!R", "=H2/L2", check_sum("R")),
    ("section", "Teil 3: Auswertung (Blatt Auswertung)"),
    ("3.1", "Fülle die Kanalübersicht: Kosten, Umsatz, Klicks, Conversions je Kanal mit SUMMEWENNS, "
     "dann CPA, ROAS und Budgetanteil. Fülle auch die Zeile Gesamt.", "Auswertung",
     "=SUMMEWENNS(Daten!$L:$L;Daten!$K:$K;$A5)\nSumme der Kosten, wo der Kanal dem Wert in A5 "
     "entspricht.\n\nWichtig für die Zeile Gesamt: CPA und ROAS aus den Summen berechnen (Kosten "
     "gesamt / Conversions gesamt), nicht den Durchschnitt der Kanalwerte nehmen. Das ist einer der "
     "häufigsten Fehler in Reportings.", check_block("Auswertung", "I5:I9", 5)),
    ("3.2", "Kosten je Kanal getrennt nach Oktober und November, dazu die Veränderung in Prozent.",
     "Auswertung", "SUMMEWENNS mit zwei Bedingungen:\n=SUMMEWENNS(Daten!$L:$L;Daten!$K:$K;$A13;"
     "Daten!$M:$M;10)\n\nVeränderung: =C13/B13-1", check_block("Auswertung", "E13:E17", 5)),
    ("3.3", "Kampagnen-Ranking: Kosten, Umsatz und ROAS je Kampagne. Lass dir dann per Formel "
     "ausgeben, welche Kampagne den höchsten und welche den niedrigsten ROAS hat.", "Auswertung",
     "Kosten je Kampagne: SUMMEWENNS über Spalte C (Kampagne).\n\nBeste Kampagne:\n"
     "=INDEX(A21:A26;VERGLEICH(MAX(E21:E26);E21:E26;0))\n\nOder mit XVERWEIS:\n"
     "=XVERWEIS(MAX(E21:E26);E21:E26;A21:A26)",
     '=IF(AND(COUNTIF(Auswertung!F21:F26,"✓ richtig")=6,Auswertung!C28="✓ richtig",'
     'Auswertung!C29="✓ richtig"),"✓ richtig",IF(AND(COUNTIF(Auswertung!F21:F26,"offen")=6,'
     'Auswertung!C28="offen",Auswertung!C29="offen"),"offen","✗ prüfen"))'),
    ("3.4", "Gegenprobe mit Pivot: Erstelle aus deiner Tabelle eine PivotTable auf einem neuen Blatt "
     "(Einfügen > PivotTable). Kanal in Zeilen, Monat in Spalten, Summe von Kosten als Werte. "
     "Stimmen die Zahlen mit 3.2 überein? Wird nicht automatisch geprüft.", "neues Blatt",
     "Falls die Pivot \"Anzahl von Kosten\" statt \"Summe\" zeigt, ist Spalte L noch Text und nicht "
     "Zahl. Dann zurück zu Aufgabe 1.3.\n\nBonus: Füge einen Datenschnitt für den Kanal ein "
     "(PivotTable-Analyse > Datenschnitt einfügen).", None),
    ("section", "Teil 4: Empfehlung (Blatt Empfehlung)"),
    ("4.1", "Rechne durch, was passiert, wenn der Kunde 2.000 € pro Monat von einem Kanal in einen "
     "anderen verschiebt. Hole die ROAS-Werte per Formel aus der Kanalübersicht und berechne den "
     "Netto-Umsatzeffekt. Probiere dann verschiedene Kanäle über die Dropdowns aus.", "Empfehlung",
     "ROAS des Ausgangskanals:\n=XVERWEIS(B5;Auswertung!$A$5:$A$8;Auswertung!$G$5:$G$8)\n\n"
     "Umsatzverlust = Betrag × ROAS Ausgangskanal\nUmsatzgewinn = Betrag × ROAS Zielkanal\n"
     "Netto = Gewinn - Verlust", check_block("Empfehlung", "C9:C13", 5)),
    ("4.2", "Schreibe deine Empfehlung an die Geschäftsführerin in 3 bis 5 Sätzen: Was ist das "
     "Ergebnis, was empfiehlst du, und mit welcher Zahl begründest du es? Vergleiche danach mit der "
     "Musterantwort im Blatt L_Empfehlung.", "Empfehlung",
     "Aufbau wie in der Beratung: zuerst die Antwort, dann die Begründung.\n\nSchau dir das "
     "Kampagnen-Ranking (3.3) genau an, bevor du einen ganzen Kanal abschreibst: Innerhalb eines "
     "Kanals können Kampagnen sehr unterschiedlich laufen.", None),
    ("4.3", "Welche Annahme in der Rechnung aus 4.1 ist am wackeligsten? Ein bis zwei Sätze.",
     "Empfehlung", "Bleibt der ROAS gleich, wenn man in einem Kanal doppelt so viel ausgibt? Und kann "
     "man bei Brand-Suchanzeigen beliebig mehr Budget ausgeben?", None),
    ("section", "Bonus"),
    ("B.1", "Färbe im Blatt Daten alle Zeilen mit ROAS unter 1 hellrot (Start > Bedingte "
     "Formatierung > Neue Regel > Formel: =$R2<1).", "Daten", "Bereich A2:R314 markieren, dann "
     "Regel mit Formel. Das $ vor dem R ist wichtig: So prüft jede Zelle der Zeile die Spalte R.",
     None),
    ("B.2", "Erstelle ein Balkendiagramm \"ROAS je Kampagne\", absteigend sortiert, so dass du es "
     "direkt in eine PowerPoint-Folie kopieren könntest: Titel mit Aussage (z. B. \"Brand-Suche "
     "bringt fast das 20-fache des Einsatzes\"), keine Gitternetzlinien, Datenbeschriftungen.",
     "Auswertung", "Sortieren: Kampagnenliste vorher nach ROAS sortieren oder eine sortierte Kopie "
     "mit =SORTIERENNACH(A21:E26;E21:E26;-1) anlegen.\n\nEinfügen in PowerPoint: Diagramm kopieren, "
     "in PowerPoint Strg+Alt+V > \"Bild\" (bleibt stabil) oder normal einfügen (bleibt verknüpft).",
     None),
]
r = 5
status_cells = []
for t in tasks:
    if t[0] == "section":
        c = wa.cell(row=r, column=1, value=t[1])
        c.font = f(bold=True, size=12, color="1F3864")
        wa.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        c.fill = LIGHTBLUE
        r += 1
        continue
    nr, text, where, hint, check = t
    wa.cell(row=r, column=1, value=nr).font = f(bold=True)
    c = wa.cell(row=r, column=2, value=text)
    c.alignment = WRAP
    c.font = f()
    wa.cell(row=r, column=3, value=where).font = f(color="595959")
    tip(wa.cell(row=r, column=4), hint)
    sc = wa.cell(row=r, column=5, value=check if check else "Selbstkontrolle")
    sc.font = f(bold=True) if check else f(italic=True, color="7F7F7F")
    if check:
        status_cells.append(f"E{r}")
    for col in range(1, 6):
        wa.cell(row=r, column=col).border = BOX
        wa.cell(row=r, column=col).alignment = WRAP
    wa.row_dimensions[r].height = max(30, 15 * (len(text) // 72 + 1) + 4)
    r += 1
status_format(wa, f"E5:E{r}")
wa.freeze_panes = "A5"

# Fortschritt auf Startblatt
n_checks = len(status_cells)
pc = ws.cell(row=PROGRESS_ROW, column=2,
             value=f'=COUNTIF(Aufgaben!E5:E{r},"✓ richtig")&" von {n_checks} automatisch geprüften '
                   f'Aufgaben gelöst"')
pc.font = f(bold=True, size=12, color="375623")

# ================================================================ Blatt Daten
wd = wb.create_sheet("Daten")
raw_head = ["Datum", "Kanal", "Kampagne", "Impressionen", "Klicks", "Kosten", "Conversions",
            "Umsatz (€)"]
user_head = ["Datum sauber (1.1)", "Kanal sauber (1.2)", "Kosten € (1.3)", "Monat (1.4)",
             "CTR (2.1)", "CPC € (2.2)", "Conv. Rate (2.3)", "CPA € (2.4)", "ROAS (2.5)"]
header(wd, 1, raw_head, fill=GREY, color="000000")
header(wd, 1, user_head, fill=PatternFill("solid", fgColor="FFD966"), color="000000",
       start_col=10)
wd.cell(row=1, column=9).fill = PatternFill(None)
for i, row in enumerate(rows):
    rr = FIRST + i
    for j, v in enumerate(row):
        c = wd.cell(row=rr, column=j + 1, value=v)
        c.font = f()
        if j == 7:
            c.number_format = "#,##0.00"
        if j in (3, 4):
            c.number_format = "#,##0"
fmts = {"J": "DD.MM.YYYY", "K": "@", "L": '#,##0.00 "€"', "M": "0", "N": "0.00%",
        "O": '#,##0.00 "€"', "P": "0.00%", "Q": '#,##0.00 "€"', "R": '0.00"x"'}
for rr in range(FIRST, LAST + 1):
    for col, nf in fmts.items():
        c = wd[f"{col}{rr}"]
        c.fill = YELLOW
        c.number_format = nf if col != "K" else "General"
        c.font = f()
for col, w in zip("ABCDEFGHIJKLMNOPQR", (12, 14, 19, 13, 9, 12, 12, 12, 3, 14, 14, 13, 10, 9, 10,
                                          11, 10, 10)):
    wd.column_dimensions[col].width = w
wd.row_dimensions[1].height = 32
wd.freeze_panes = "A2"

# ================================================================ Blatt Mapping
wm = wb.create_sheet("Mapping")
header(wm, 1, ["Schreibweise im Export", "Einheitlicher Kanal"])
for i, (k, v) in enumerate(MAPPING):
    wm.cell(row=2 + i, column=1, value=k).font = f()
    wm.cell(row=2 + i, column=2, value=v).font = f()
wm.column_dimensions["A"].width = 26
wm.column_dimensions["B"].width = 22
wm["D1"] = ("So eine Zuordnungstabelle legt man in Projekten fast immer an. Kommt im nächsten Export "
            "eine neue Schreibweise vor, ergänzt man nur hier eine Zeile.")
wm["D1"].font = f(italic=True, color="595959")
wm["D1"].alignment = WRAP
wm.column_dimensions["D"].width = 50
wm.row_dimensions[1].height = 48
MAP_A = f"Mapping!$A$2:$A${1 + len(MAPPING)}"
MAP_B = f"Mapping!$B$2:$B${1 + len(MAPPING)}"

# ================================================================ Blatt L_Daten (Lösung)
wl = wb.create_sheet("L_Daten")
header(wl, 1, raw_head[:1], fill=GREY, color="000000")
wl["A1"] = "Musterlösung. Die Formeln stehen in den Spalten J bis R, wie im Blatt Daten."
header(wl, 1, user_head, fill=PatternFill("solid", fgColor="A9D08E"), color="000000",
       start_col=10)


def sol_formulas(rr, sheet_prefix, self_prefix=""):
    a = f"{sheet_prefix}A{rr}"
    t = f'SUBSTITUTE(SUBSTITUTE({sheet_prefix}F{rr}," €",""),".","")'
    s = self_prefix
    return {
        "J": (f'=IF(MID({a},5,1)="-",DATE(LEFT({a},4),MID({a},6,2),MID({a},9,2)),'
              f'DATE(RIGHT({a},4),MID({a},4,2),LEFT({a},2)))'),
        "K": f"=INDEX({MAP_B},MATCH(TRIM({sheet_prefix}B{rr}),{MAP_A},0))",
        "L": f'=VALUE(LEFT({t},FIND(",",{t})-1))+VALUE(RIGHT({t},2))/100',
        "M": f"=MONTH({s}J{rr})",
        "N": f"={sheet_prefix}E{rr}/{sheet_prefix}D{rr}",
        "O": f"={s}L{rr}/{sheet_prefix}E{rr}",
        "P": f"={sheet_prefix}G{rr}/{sheet_prefix}E{rr}",
        "Q": f'=IF({sheet_prefix}G{rr}=0,"",{s}L{rr}/{sheet_prefix}G{rr})',
        "R": f"={sheet_prefix}H{rr}/{s}L{rr}",
    }


for rr in range(FIRST, LAST + 1):
    for col, formula in sol_formulas(rr, "Daten!").items():
        c = wl[f"{col}{rr}"]
        c.value = formula
        c.number_format = fmts[col] if col != "K" else "General"
        c.font = f()
    if TESTMODE:  # Nutzerzellen mit derselben Logik füllen
        for col, formula in sol_formulas(rr, "").items():
            wd[f"{col}{rr}"].value = formula

# ================================================================ Blatt Auswertung
CHANNELS = ["Google Ads", "Meta", "LinkedIn", "Newsletter"]


def build_auswertung(wsx, solution):
    title(wsx, "Auswertung" if not solution else "Musterlösung Auswertung",
          "Gelbe Zellen ausfüllen. Status rechts prüft automatisch." if not solution else None)
    src = "L_Daten" if solution else "Daten"
    K, L, M = (f"{src}!$K${FIRST}:$K${LAST}", f"{src}!$L${FIRST}:$L${LAST}",
               f"{src}!$M${FIRST}:$M${LAST}")
    H, E, G, C = (f"Daten!$H${FIRST}:$H${LAST}", f"Daten!$E${FIRST}:$E${LAST}",
                  f"Daten!$G${FIRST}:$G${LAST}", f"Daten!$C${FIRST}:$C${LAST}")
    wsx["A3"] = "3.1 Kanalübersicht Oktober bis November 2026"
    wsx["A3"].font = f(bold=True, size=12, color="1F3864")
    header(wsx, 4, ["Kanal", "Kosten (€)", "Umsatz (€)", "Klicks", "Conversions", "CPA (€)",
                    "ROAS", "Budgetanteil", "Status"])
    for i, ch in enumerate(CHANNELS + ["Gesamt"]):
        rr = 5 + i
        wsx[f"A{rr}"] = ch
        wsx[f"A{rr}"].font = f(bold=(ch == "Gesamt"))
        if solution:
            if ch != "Gesamt":
                wsx[f"B{rr}"] = f"=SUMIFS({L},{K},$A{rr})"
                wsx[f"C{rr}"] = f"=SUMIFS({H},{K},$A{rr})"
                wsx[f"D{rr}"] = f"=SUMIFS({E},{K},$A{rr})"
                wsx[f"E{rr}"] = f"=SUMIFS({G},{K},$A{rr})"
                wsx[f"H{rr}"] = f"=B{rr}/$B$9"
            else:
                for col in "BCDEH":
                    wsx[f"{col}{rr}"] = f"=SUM({col}5:{col}8)"
            wsx[f"F{rr}"] = f"=B{rr}/E{rr}"
            wsx[f"G{rr}"] = f"=C{rr}/B{rr}"
        else:
            wsx[f"I{rr}"] = (f'=IFERROR(IF(COUNT(B{rr}:H{rr})=0,"offen",IF(SUMPRODUCT(--(ABS('
                             f'B{rr}:H{rr}-L_Auswertung!B{rr}:H{rr})<=0.0005*ABS(L_Auswertung!'
                             f'B{rr}:H{rr})+0.005))=7,"✓ richtig","✗ prüfen")),"✗ prüfen")')
        for col, nf in zip("BCDEFGH", ['#,##0.00', '#,##0.00', '#,##0', '#,##0', '#,##0.00',
                                         '0.00"x"', '0.0%']):
            c = wsx[f"{col}{rr}"]
            c.number_format = nf
            if not solution:
                c.fill = YELLOW
    wsx["A11"] = "3.2 Kosten nach Monat"
    wsx["A11"].font = f(bold=True, size=12, color="1F3864")
    header(wsx, 12, ["Kanal", "Oktober (€)", "November (€)", "Veränderung", "Status"])
    for i, ch in enumerate(CHANNELS + ["Gesamt"]):
        rr = 13 + i
        wsx[f"A{rr}"] = ch
        wsx[f"A{rr}"].font = f(bold=(ch == "Gesamt"))
        if solution:
            if ch != "Gesamt":
                wsx[f"B{rr}"] = f"=SUMIFS({L},{K},$A{rr},{M},10)"
                wsx[f"C{rr}"] = f"=SUMIFS({L},{K},$A{rr},{M},11)"
            else:
                wsx[f"B{rr}"] = "=SUM(B13:B16)"
                wsx[f"C{rr}"] = "=SUM(C13:C16)"
            wsx[f"D{rr}"] = f"=C{rr}/B{rr}-1"
        else:
            wsx[f"E{rr}"] = (f'=IFERROR(IF(COUNT(B{rr}:D{rr})=0,"offen",IF(SUMPRODUCT(--(ABS('
                             f'B{rr}:D{rr}-L_Auswertung!B{rr}:D{rr})<=0.0005*ABS(L_Auswertung!'
                             f'B{rr}:D{rr})+0.005))=3,"✓ richtig","✗ prüfen")),"✗ prüfen")')
        for col, nf in zip("BCD", ['#,##0.00', '#,##0.00', '+0.0%;-0.0%;0.0%']):
            wsx[f"{col}{rr}"].number_format = nf
            if not solution:
                wsx[f"{col}{rr}"].fill = YELLOW
    wsx["A19"] = "3.3 Kampagnen-Ranking"
    wsx["A19"].font = f(bold=True, size=12, color="1F3864")
    header(wsx, 20, ["Kampagne", "Kanal", "Kosten (€)", "Umsatz (€)", "ROAS", "Status"])
    for i, camp in enumerate(CAMPAIGN_NAMES):
        rr = 21 + i
        wsx[f"A{rr}"] = camp
        wsx[f"B{rr}"] = CAMPAIGN_CHANNEL[camp]
        if solution:
            wsx[f"C{rr}"] = f"=SUMIFS({L},{C},$A{rr})"
            wsx[f"D{rr}"] = f"=SUMIFS({H},{C},$A{rr})"
            wsx[f"E{rr}"] = f"=D{rr}/C{rr}"
        else:
            wsx[f"F{rr}"] = (f'=IFERROR(IF(COUNT(C{rr}:E{rr})=0,"offen",IF(SUMPRODUCT(--(ABS('
                             f'C{rr}:E{rr}-L_Auswertung!C{rr}:E{rr})<=0.0005*ABS(L_Auswertung!'
                             f'C{rr}:E{rr})+0.005))=3,"✓ richtig","✗ prüfen")),"✗ prüfen")')
        for col, nf in zip("CDE", ['#,##0.00', '#,##0.00', '0.00"x"']):
            wsx[f"{col}{rr}"].number_format = nf
            if not solution:
                wsx[f"{col}{rr}"].fill = YELLOW
    wsx["A28"] = "Höchster ROAS:"
    wsx["A29"] = "Niedrigster ROAS:"
    for rr, fn in ((28, "MAX"), (29, "MIN")):
        wsx[f"A{rr}"].font = f(bold=True)
        if solution:
            wsx[f"B{rr}"] = f"=INDEX(A21:A26,MATCH({fn}(E21:E26),E21:E26,0))"
        else:
            wsx[f"B{rr}"].fill = YELLOW
            wsx[f"C{rr}"] = (f'=IFERROR(IF(B{rr}="","offen",IF(TRIM(B{rr})=L_Auswertung!B{rr},'
                             f'"✓ richtig","✗ prüfen")),"✗ prüfen")')
    if TESTMODE and not solution:
        # Lösungsformeln in Nutzerzellen kopieren (zum Testen der Prüfungen)
        tmp = wb.create_sheet("_tmp")
        build_auswertung(tmp, True)
        for row in tmp.iter_rows(min_row=5, max_row=29):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and c.column <= 8:
                    wsx[c.coordinate] = c.value.replace("L_Daten!", "Daten!")
        wb.remove(tmp)
    for col, w in zip("ABCDEFGHI", (20, 14, 14, 11, 12, 12, 10, 13, 13)):
        wsx.column_dimensions[col].width = w
    if not solution:
        for ref in ("I5:I9", "E13:E17", "F21:F26", "C28:C29"):
            status_format(wsx, ref)
    for row in wsx.iter_rows():
        for c in row:
            if c.font.name != FN:
                c.font = f(bold=c.font.bold, size=c.font.size, color=c.font.color,
                           italic=c.font.italic)


wauf = wb.create_sheet("Auswertung")
build_auswertung(wauf, False)
wlauf = wb.create_sheet("L_Auswertung")
build_auswertung(wlauf, True)

# ================================================================ Blatt Empfehlung


def build_empfehlung(wsx, solution):
    title(wsx, "Empfehlung" if not solution else "Musterlösung Empfehlung")
    wsx.column_dimensions["A"].width = 40
    wsx.column_dimensions["B"].width = 16
    wsx.column_dimensions["C"].width = 14
    for col in "DEFG":
        wsx.column_dimensions[col].width = 14
    wsx["A3"] = "Annahmen (blaue Werte darfst du ändern)"
    wsx["A3"].font = f(bold=True, size=12, color="1F3864")
    labels = [(4, "Verschiebebetrag pro Monat (€)"), (5, "Budget abziehen von Kanal"),
              (6, "Budget verschieben zu Kanal")]
    for rr, lab in labels:
        wsx[f"A{rr}"] = lab
    if not solution:
        wsx["B4"], wsx["B5"], wsx["B6"] = 2000, "LinkedIn", "Google Ads"
        for rr in (4, 5, 6):
            wsx[f"B{rr}"].font = f(color="0000FF", bold=True)
            wsx[f"B{rr}"].border = BOX
        wsx["B4"].number_format = '#,##0 "€"'
        dv = DataValidation(type="list", formula1='"Google Ads,Meta,LinkedIn,Newsletter"',
                            allow_blank=False)
        wsx.add_data_validation(dv)
        dv.add("B5")
        dv.add("B6")
        wsx["C4"] = "Annahme: Wert vom Kurs vorgegeben, zum Durchspielen gedacht."
        wsx["C4"].font = f(italic=True, color="7F7F7F")
    else:
        wsx["B4"], wsx["B5"], wsx["B6"] = "=Empfehlung!B4", "=Empfehlung!B5", "=Empfehlung!B6"
        wsx["B4"].number_format = '#,##0 "€"'
    wsx["A8"] = "4.1 Deine Berechnung"
    wsx["A8"].font = f(bold=True, size=12, color="1F3864")
    calc = [(9, "ROAS Ausgangskanal", '0.00"x"'), (10, "ROAS Zielkanal", '0.00"x"'),
            (11, "Umsatzverlust im Ausgangskanal (€)", '#,##0'),
            (12, "Umsatzgewinn im Zielkanal (€)", '#,##0'),
            (13, "Netto-Umsatzeffekt pro Monat (€)", '+#,##0;-#,##0;0')]
    if not solution:
        wsx["C8"] = "Status"
        wsx["C8"].font = f(bold=True)
    src = "L_Auswertung" if solution else "Auswertung"
    for rr, lab, nf in calc:
        wsx[f"A{rr}"] = lab
        c = wsx[f"B{rr}"]
        c.number_format = nf
        if solution or TESTMODE:
            c.value = {
                9: f"=INDEX({src}!$G$5:$G$8,MATCH($B$5,{src}!$A$5:$A$8,0))",
                10: f"=INDEX({src}!$G$5:$G$8,MATCH($B$6,{src}!$A$5:$A$8,0))",
                11: "=$B$4*B9", 12: "=$B$4*B10", 13: "=B12-B11"}[rr]
            if TESTMODE and not solution:
                c.value = c.value.replace("L_Auswertung", "Auswertung")
        if not solution:
            c.fill = YELLOW
            c.border = BOX
            wsx[f"C{rr}"] = (f'=IFERROR(IF(B{rr}="","offen",IF(ABS(B{rr}-L_Empfehlung!B{rr})<='
                             f'0.001*ABS(L_Empfehlung!B{rr})+0.01,"✓ richtig","✗ prüfen")),'
                             f'"✗ prüfen")')
    if not solution:
        status_format(wsx, "C9:C13")
    wsx["A15"] = "4.2 Deine Empfehlung an die Geschäftsführerin (3 bis 5 Sätze)"
    wsx["A22"] = "4.3 Welche Annahme ist am wackeligsten?"
    for rr in (15, 22):
        wsx[f"A{rr}"].font = f(bold=True, size=12, color="1F3864")
    wsx.merge_cells("A16:G20")
    wsx.merge_cells("A23:G26")
    for anchor in ("A16", "A23"):
        wsx[anchor].alignment = WRAP
        wsx[anchor].font = f()
        if not solution:
            wsx[anchor].fill = YELLOW
    if solution:
        wsx["A16"] = (
            "Musterantwort (die Logik zählt, nicht die exakte Formulierung): "
            "Insgesamt bringen die Kampagnen das 4,2-fache des Budgets als Umsatz. Die Kanalwerte "
            "täuschen aber: Google Ads (5,5x) lebt fast nur von der Brand-Suche (19,5x), "
            "Search_Generic liegt bei 2,3x. Der Newsletter (41x) sieht am besten aus, weil nur die "
            "Versandkosten von 45 € pro Mail erfasst sind; die Kosten für den Aufbau der Liste fehlen. "
            "Am schwächsten sind Prospecting_Video (1,3x) und LinkedIn (1,7x). Empfehlung: im "
            "Dezember 2.000 € von LinkedIn in Retargeting verschieben, bei gleichem ROAS wären das "
            "rund 9.000 € mehr Umsatz im Monat. Prospecting nicht pauschal kürzen, weil es "
            "vermutlich die Besucher liefert, die Retargeting später zurückholt. Das vorher mit einem "
            "zweiwöchigen Test prüfen.")
        wsx["A23"] = (
            "Musterantwort: Die Rechnung unterstellt, dass der ROAS konstant bleibt, wenn man mehr "
            "Budget in einen Kanal steckt. In der Praxis sinkt er meist (abnehmender Grenzertrag). "
            "Bei der Brand-Suche ist das Volumen zudem begrenzt: Mehr Geld bringt dort kaum mehr "
            "Klicks, weil nicht mehr Leute nach der Marke suchen. Außerdem ist ROAS ein Umsatzmaß; "
            "bei LinkedIn (B2B, hoher Warenkorb) könnte der Kundenwert über die Zeit höher sein.")
        wsx.row_dimensions[16].height = 40


wemp = wb.create_sheet("Empfehlung")
build_empfehlung(wemp, False)
wlemp = wb.create_sheet("L_Empfehlung")
build_empfehlung(wlemp, True)
for row in list(wemp.iter_rows()) + list(wlemp.iter_rows()):
    for c in row:
        if c.font.name != FN:
            c.font = f(bold=c.font.bold, size=c.font.size, color=c.font.color, italic=c.font.italic)

# ================================================================ Blatt Spickzettel
wsz = wb.create_sheet("Spickzettel")
title(wsz, "Spickzettel Modul 1",
      "Deutsche Funktionsnamen mit Semikolon. Englische Anleitungen im Netz nutzen die "
      "englischen Namen und Kommas.")
header(wsz, 4, ["Funktion (DE)", "Englisch", "Was sie macht", "Beispiel aus diesem Modul"])
cheat = [
    ("WENN", "IF", "Prüft eine Bedingung, liefert Wert A oder B", '=WENN(G2=0;"";L2/G2)'),
    ("DATUM", "DATE", "Baut ein Datum aus Jahr, Monat, Tag", "=DATUM(LINKS(A2;4);TEIL(A2;6;2);TEIL(A2;9;2))"),
    ("LINKS / RECHTS / TEIL", "LEFT / RIGHT / MID", "Schneidet Zeichen aus einem Text", "=TEIL(A2;5;1)"),
    ("GLÄTTEN", "TRIM", "Entfernt überflüssige Leerzeichen", "=GLÄTTEN(B2)"),
    ("WECHSELN", "SUBSTITUTE", "Ersetzt Text durch anderen Text", '=WECHSELN(F2;" €";"")'),
    ("ZAHLENWERT", "NUMBERVALUE", "Wandelt Text in Zahl, mit festgelegten Trennzeichen",
     '=ZAHLENWERT(WECHSELN(F2;" €";"");",";".")'),
    ("XVERWEIS", "XLOOKUP", "Sucht einen Wert und gibt den passenden Wert daneben zurück",
     "=XVERWEIS(GLÄTTEN(B2);Mapping!$A$2:$A$14;Mapping!$B$2:$B$14)"),
    ("SVERWEIS", "VLOOKUP", "Ältere Variante von XVERWEIS (Excel 2019 und älter)",
     "=SVERWEIS(GLÄTTEN(B2);Mapping!$A$2:$B$14;2;FALSCH)"),
    ("MONAT", "MONTH", "Monatsnummer eines Datums", "=MONAT(J2)"),
    ("SUMMEWENNS", "SUMIFS", "Summiert, wenn eine oder mehrere Bedingungen erfüllt sind",
     "=SUMMEWENNS(Daten!$L:$L;Daten!$K:$K;$A5;Daten!$M:$M;10)"),
    ("INDEX + VERGLEICH", "INDEX + MATCH", "Flexibles Nachschlagen, funktioniert in jeder Version",
     "=INDEX(A21:A26;VERGLEICH(MAX(E21:E26);E21:E26;0))"),
    ("", "", "", ""),
    ("Tastenkürzel", "", "", ""),
    ("Strg + T", "", "Bereich als intelligente Tabelle formatieren", ""),
    ("F4", "", "Beim Bearbeiten einer Formel: $-Zeichen setzen (A1 → $A$1 → A$1 → $A1)", ""),
    ("Strg + Umschalt + Pfeil", "", "Bis zum Ende der Daten markieren", ""),
    ("Doppelklick auf das Ausfüllkästchen", "", "Formel bis zur letzten Datenzeile kopieren", ""),
    ("Strg + H", "", "Suchen und Ersetzen", ""),
    ("Strg + Umschalt + 5", "", "Als Prozent formatieren", ""),
    ("Strg + 1", "", "Zellen formatieren", ""),
    ("Alt + N, V", "", "PivotTable einfügen (Windows)", ""),
]
for i, row in enumerate(cheat):
    for j, v in enumerate(row):
        c = wsz.cell(row=5 + i, column=1 + j, value=v)
        if isinstance(v, str) and v.startswith("="):
            c.data_type = "s"
            c.quotePrefix = True
        c.font = f(bold=(j == 0 or row[0] == "Tastenkürzel"))
        c.alignment = WRAP
for col, w in zip("ABCD", (30, 20, 55, 62)):
    wsz.column_dimensions[col].width = w

# ---------------------------------------------------------------- Abschluss
for name in ("L_Daten", "L_Auswertung", "L_Empfehlung"):
    wb[name].sheet_state = "hidden"
    wb[name].sheet_properties.tabColor = "A9D08E"
for name in ("Daten", "Auswertung", "Empfehlung"):
    wb[name].sheet_properties.tabColor = "FFD966"
wb["Start"].sheet_properties.tabColor = "1F3864"
wb["Aufgaben"].sheet_properties.tabColor = "1F3864"
# Reihenfolge: Start, Aufgaben, Daten, Mapping, Auswertung, Empfehlung, Spickzettel, Lösungen
order = ["Start", "Aufgaben", "Daten", "Mapping", "Auswertung", "Empfehlung", "Spickzettel",
         "L_Daten", "L_Auswertung", "L_Empfehlung"]
wb._sheets = [wb[n] for n in order]
wb.active = 0
for wsx in wb.worksheets:
    wsx.page_setup.orientation = "landscape"
    wsx.page_setup.fitToWidth = 1
    wsx.page_setup.fitToHeight = 0
    wsx.sheet_properties.pageSetUpPr.fitToPage = True
for wsx in wb.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            if c.font is not None and c.font.name != FN:
                c.font = f(bold=c.font.bold, italic=c.font.italic, size=c.font.size,
                           color=c.font.color)
wb.save(OUT)
print("rows", N, "checks", n_checks)
