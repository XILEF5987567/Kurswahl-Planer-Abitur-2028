from itertools import combinations
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter

OUT = "Kurswahl-Planer Abitur 2028.xlsx"

# ---------------- Stammdaten ----------------
# Fach, AF, Kategorie, LF, Mdl, Std, Angeboten, Hinweis, AutoPflicht
FS_HINT = "Als LF / Pflicht-Fremdsprache: spätestens ab Klasse 8 begonnen"
F = [
    ("Deutsch", "I", "Deutsch", "ja", "ja", 3, "ja", "", "ja"),
    ("Mathematik", "III", "Mathematik", "ja", "ja", 3, "ja", "", "ja"),
    ("Englisch", "I", "Fremdsprache", "ja", "ja", 3, "ja", FS_HINT, ""),
    ("Französisch", "I", "Fremdsprache", "ja", "ja", 3, "ja", FS_HINT, ""),
    ("Latein", "I", "Fremdsprache", "ja", "ja", 3, "ja", FS_HINT, ""),
    ("Spanisch", "I", "Fremdsprache", "ja", "ja", 3, "ja", FS_HINT, ""),
    ("Italienisch", "I", "Fremdsprache", "ja", "ja", 3, "nein", FS_HINT, ""),
    ("Russisch", "I", "Fremdsprache", "ja", "ja", 3, "nein", FS_HINT, ""),
    ("Griechisch", "I", "Fremdsprache", "ja", "ja", 3, "nein", FS_HINT, ""),
    ("Portugiesisch", "I", "Fremdsprache", "ja", "ja", 3, "nein", FS_HINT, ""),
    ("Chinesisch", "I", "Fremdsprache", "ja", "ja", 3, "nein", FS_HINT, ""),
    ("Spät beginnende Fremdsprache", "I", "Spät-FS", "nein", "bedingt", 3, "nein",
     "Mündlich nur, wenn Unterricht ab der Einführungsphase besucht wurde; zählt nicht als Pflicht-Fremdsprache; Stundenzahl ggf. anpassen", ""),
    ("Bildende Kunst", "I", "Kunst/Musik", "ja", "ja", 2, "ja", "Als LF: schriftlicher + fachpraktischer Prüfungsteil", ""),
    ("Musik", "I", "Kunst/Musik", "ja", "ja", 2, "ja", "Als LF: schriftlicher + fachpraktischer Prüfungsteil", ""),
    ("Literatur und Theater", "I", "Wahlbereich", "nein", "ja", 2, "ja", "Wahlbereich, mündlich prüfbar", ""),
    ("Vertiefungskurs Sprache", "I", "Wahlbereich", "nein", "ja", 2, "ja", "Wahlbereich, mündlich prüfbar", ""),
    ("Literatur", "I", "Wahlbereich", "nein", "nein", 2, "nein", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Geschichte", "II", "Gesellschaft", "ja", "ja", 2, "ja", "", "ja"),
    ("Geographie", "II", "Gesellschaft", "ja", "bedingt", 2, "ja",
     "Mündlich nur bei Belegung über 4 Halbjahre (wird hier automatisch eingerechnet)", "ja"),
    ("Gemeinschaftskunde", "II", "Gesellschaft", "ja", "bedingt", 2, "ja",
     "Mündlich nur bei Belegung über 4 Halbjahre (wird hier automatisch eingerechnet)", "ja"),
    ("Wirtschaft", "II", "Gesellschaft", "ja", "ja", 2, "ja", "Als LF: Geographie und Gemeinschaftskunde nur je 1 Pflichtkurs", ""),
    ("Religionslehre", "II", "Religion/Ethik", "bedingt", "bedingt", 2, "ja",
     "Als LF/mündlich: mind. 1 Halbjahr Religion in der Einführungsphase (mündlich sonst Überprüfung)", ""),
    ("Ethik", "II", "Religion/Ethik", "bedingt", "bedingt", 2, "ja",
     "Als LF/mündlich: mind. 1 Halbjahr Ethik in der Einführungsphase (mündlich sonst Überprüfung)", ""),
    ("Philosophie", "II", "Wahlbereich", "nein", "nein", 2, "ja", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Psychologie", "II", "Wahlbereich", "nein", "nein", 2, "ja", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Biologie", "III", "Naturwissenschaft", "ja", "ja", 3, "ja", "", ""),
    ("Chemie", "III", "Naturwissenschaft", "ja", "ja", 3, "ja", "", ""),
    ("Physik", "III", "Naturwissenschaft", "ja", "ja", 3, "ja", "", ""),
    ("NwT", "III", "NwT", "bedingt", "ja", 3, "ja",
     "Naturwissenschaft und Technik: als LF nur im Schulversuch; als Basisfach zählt NwT als 2. Naturwissenschaft", ""),
    ("Informatik", "III", "Informatik", "bedingt", "bedingt", 2, "ja",
     "Als LF/Pflichtfach nur im Schulversuch; mündlich nur, wenn AG spätestens ab der Einführungsphase besucht", ""),
    ("Vertiefungskurs Mathematik", "III", "Wahlbereich", "nein", "ja", 2, "ja", "Wahlbereich, mündlich prüfbar", ""),
    ("Darstellende Geometrie", "III", "Wahlbereich", "nein", "nein", 2, "nein", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Digitale mathematische Werkzeuge", "III", "Wahlbereich", "nein", "nein", 2, "nein", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Astronomie", "III", "Wahlbereich", "nein", "nein", 2, "nein", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Geologie", "III", "Wahlbereich", "nein", "nein", 2, "nein", "Wahlbereich, nicht mündlich prüfbar", ""),
    ("Sport", "–", "Sport", "ja", "bedingt", 2, "ja",
     "Kein Aufgabenfeld. Sport als mündliches Prüfungsfach regelt der Leitfaden nicht ausdrücklich – beim Oberstufenberater nachfragen", "ja"),
    ("Seminarkurs", "–", "Seminarkurs", "nein", "nein", 3, "ja",
     "Meist 3-stündig über 2 Halbjahre, zählt als 2 Kurse; kann als besondere Lernleistung eingebracht werden", ""),
    ("Arbeitsgemeinschaft (z. B. Chor)", "–", "AG", "nein", "nein", 1, "ja",
     "Keine Kurse; Spalte F = durchschnittliche Wochenstunden über alle 4 Halbjahre", ""),
    ("Besondere Lernleistung (AF I)", "I", "BLL", "nein", "ja", 0, "ja",
     "Seminarkurs oder z. B. Jugend forscht; ersetzt eine mündliche Prüfung (nicht Deutsch/Mathe); das Aufgabenfeld legt die Schule fest", ""),
    ("Besondere Lernleistung (AF II)", "II", "BLL", "nein", "ja", 0, "ja",
     "Seminarkurs oder z. B. Jugend forscht; ersetzt eine mündliche Prüfung (nicht Deutsch/Mathe); das Aufgabenfeld legt die Schule fest", ""),
    ("Besondere Lernleistung (AF III)", "III", "BLL", "nein", "ja", 0, "ja",
     "Seminarkurs oder z. B. Jugend forscht; ersetzt eine mündliche Prüfung (nicht Deutsch/Mathe); das Aufgabenfeld legt die Schule fest", ""),
]
N = len(F)
LAST = N + 1  # letzte Datenzeile im Blatt Fächer
R = lambda col: f"Fächer!${col}$2:${col}${LAST}"

# ---------------- Styles ----------------
FONT = "Arial"
def font(**kw):
    kw.setdefault("name", FONT); kw.setdefault("size", 10)
    return Font(**kw)
NAVY = "1F3864"
fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
F_HEAD = fill(NAVY)
F_SUB = fill("D9E1F2")
F_INPUT = fill("FFF2CC")
F_CALC = fill("F2F2F2")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="center")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()
wp = wb.active; wp.title = "Wahlplaner"
ko = wb.create_sheet("Kombinationen")
fa = wb.create_sheet("Fächer")
rg = wb.create_sheet("Regeln")
li = wb.create_sheet("Listen")
ca = wb.create_sheet("Calc")

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False

def section(ws, row, text, c1=1, c2=4):
    ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    c = ws.cell(row=row, column=c1, value=text)
    c.font = font(bold=True, color="FFFFFF", size=11); c.fill = F_HEAD
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = 22

# ---------------- Fächer ----------------
heads = ["Fach", "Aufgaben-feld", "Kategorie", "Als LF wählbar", "Als mündl. Prüfung", "Std./Woche als Basisfach",
         "Angeboten an meiner Schule?", "Hinweis / Voraussetzung", "Automatisch Pflicht",
         "ist LF", "ist mündl.", "in Schritt 3 gewählt", "FS/NW-Pflichtslot", "Kunst/Musik-Slot",
         "Kurse belegt", "Ø Std./HJ", "anrechnungs-pflichtig", "Rolle", "belegt", "Lauf-Nr."]
for i, h in enumerate(heads, 1):
    c = fa.cell(row=1, column=i, value=h)
    c.font = font(bold=True, color="FFFFFF"); c.alignment = CENTER; c.border = BOX
    c.fill = F_HEAD if i <= 9 else fill("7F7F7F")
fa.row_dimensions[1].height = 42
for r, row in enumerate(F, 2):
    for i, v in enumerate(row, 1):
        c = fa.cell(row=r, column=i, value=v)
        c.font = font(); c.border = BOX
        c.alignment = WRAP if i == 8 else Alignment(vertical="center", horizontal="left" if i in (1, 3) else "center")
    fa.cell(row=r, column=6).font = font(color="0000FF")
    fa.cell(row=r, column=7).fill = F_INPUT
    f = {
        "J": f'=IF(COUNTIF(Wahlplaner!$B$5:$B$7,$A{r})>0,1,0)',
        "K": f'=IF(COUNTIF(Wahlplaner!$B$16:$B$17,$A{r})>0,1,0)',
        "L": f'=IF(COUNTIF(Wahlplaner!$B$21:$B$25,$A{r})+COUNTIF(Wahlplaner!$B$27:$B$30,$A{r})>0,1,0)',
        "M": f'=IF(COUNTIF(Wahlplaner!$B$23:$B$25,$A{r})>0,1,0)',
        "N": f'=IF(Wahlplaner!$B$22=$A{r},1,0)',
        "O": (f'=IF(J{r}=1,4,IF(OR($C{r}="BLL",$C{r}="AG"),0,'
              f'IF(OR($A{r}="Geographie",$A{r}="Gemeinschaftskunde"),IF(OR(K{r}=1,L{r}=1),4,IF(Calc!$B$32,1,2)),'
              f'IF($C{r}="Seminarkurs",IF(L{r}=1,2,0),IF(OR($I{r}="ja",K{r}=1,L{r}=1),4,0)))))'),
        "P": f'=IF(J{r}=1,5,IF($C{r}="AG",IF(L{r}=1,$F{r},0),O{r}*$F{r}/4))',
        "Q": (f'=IF(J{r}=1,4,MAX(IF(AND(OR($A{r}="Deutsch",$A{r}="Mathematik",$A{r}="Geschichte"),O{r}>0),4,0),'
              f'IF(OR($A{r}="Geographie",$A{r}="Gemeinschaftskunde"),IF(K{r}=1,4,IF(Calc!$B$32,1,2)),0),'
              f'IF(N{r}=1,2,0),IF(M{r}=1,4,0),IF(AND(K{r}=1,$C{r}<>"BLL"),4,0)))'),
        "R": (f'=IF(AND($C{r}="BLL",K{r}=1),"Besondere Lernleistung (statt mündl. Prüfung)",'
              f'IF(J{r}=1,"Leistungsfach (5-stündig)",IF(AND($C{r}="AG",L{r}=1),"Arbeitsgemeinschaft",'
              f'IF(AND($C{r}="Seminarkurs",O{r}>0),"Seminarkurs (2 Halbjahre)",'
              f'IF(O{r}>0,"Basisfach ("&$F{r}&"-stündig)",""))))&IF(AND(K{r}=1,$C{r}<>"BLL")," + mündl. Prüfung",""))'),
        "S": f'=IF(R{r}<>"",1,0)',
        "T": f'=IF(S{r}=0,"",IF(J{r}=1,COUNTIF(J$2:J{r},1),SUM(J$2:J${LAST})+COUNTIFS(S$2:S{r},1,J$2:J{r},0)))',
    }
    for col, formula in f.items():
        c = fa[f"{col}{r}"]; c.value = formula
        c.font = font(color="595959"); c.fill = F_CALC; c.border = BOX
        c.alignment = Alignment(vertical="center", horizontal="center")
widths = [30, 9, 17, 10, 11, 11, 12, 60, 10, 6, 7, 9, 9, 9, 8, 8, 10, 36, 7, 7]
for i, w in enumerate(widths, 1):
    fa.column_dimensions[get_column_letter(i)].width = w
fa.freeze_panes = "B2"
dv_ja = DataValidation(type="list", formula1='"ja,nein"', allow_blank=False)
fa.add_data_validation(dv_ja); dv_ja.add(f"G2:G{LAST}")
fa.cell(row=LAST + 2, column=1, value="So benutzt du dieses Blatt:").font = font(bold=True)
notes = [
    "Spalte G (gelb): Setz auf „nein“, was deine Schule nicht anbietet – der Wahlplaner warnt dann, und im Blatt „Kombinationen“ kannst du danach filtern.",
    "Spalte F (blau): Wochenstunden als Basisfach laut Leitfaden S. 7 (D, M, Fremdsprachen, Naturwissenschaften, NwT 3-stündig, alle anderen 2-stündig). Bei Abweichungen an deiner Schule anpassen.",
    "Graue Spalten J–T rechnen automatisch – bitte nicht ändern.",
    "Die Vorbelegung von Spalte G ist nur eine Schätzung – bitte mit dem Kursangebot deiner Schule abgleichen.",
]
for k, t in enumerate(notes):
    c = fa.cell(row=LAST + 3 + k, column=1, value="• " + t); c.font = font(size=9, color="595959")

# ---------------- Listen (Dropdowns) ----------------
names = [r[0] for r in F]
lists = {
    "LF": [r[0] for r in F if r[3] in ("ja", "bedingt")],
    "Mdl": [r[0] for r in F if r[4] in ("ja", "bedingt")],
    "RelEthik": ["Religionslehre", "Ethik"],
    "KuMu": ["Bildende Kunst", "Musik"],
    "FSNW": [r[0] for r in F if r[2] in ("Fremdsprache", "Naturwissenschaft", "NwT", "Informatik")],
    "Wahl": [r[0] for r in F if r[2] != "BLL"],
}
list_ref = {}
for ci, (k, vals) in enumerate(lists.items(), 1):
    li.cell(row=1, column=ci, value=k).font = font(bold=True)
    for ri, v in enumerate(vals, 2):
        li.cell(row=ri, column=ci, value=v).font = font()
    col = get_column_letter(ci)
    list_ref[k] = f"=Listen!${col}$2:${col}${len(vals) + 1}"
li.sheet_state = "hidden"

# ---------------- Calc (Hilfsrechnungen) ----------------
ca["A1"] = "Hilfsrechnungen für den Wahlplaner – nicht ändern"; ca["A1"].font = font(bold=True)
slots = [("LF 1", "Wahlplaner!B5"), ("LF 2", "Wahlplaner!B6"), ("LF 3", "Wahlplaner!B7"),
         ("Mündlich 1", "Wahlplaner!B16"), ("Mündlich 2", "Wahlplaner!B17")]
for i, h in enumerate(["Slot", "Fach", "Kategorie", "AF", "Kernfach", "LF wählbar", "mündl. wählbar", "angeboten", "Hinweis"], 1):
    ca.cell(row=2, column=i, value=h).font = font(bold=True)
def lk(col, r):
    return f'=IF($B{r}="","",IFERROR(INDEX({R(col)},MATCH($B{r},{R("A")},0))&"",""))'
for k, (lab, ref) in enumerate(slots):
    r = 3 + k
    ca[f"A{r}"] = lab
    ca[f"B{r}"] = f'=IF({ref}="","",{ref})'
    ca[f"C{r}"] = lk("C", r); ca[f"D{r}"] = lk("B", r)
    ca[f"E{r}"] = f'=IF(OR(C{r}="Deutsch",C{r}="Mathematik",C{r}="Fremdsprache",C{r}="Naturwissenschaft"),1,0)'
    ca[f"F{r}"] = lk("D", r); ca[f"G{r}"] = lk("E", r); ca[f"H{r}"] = lk("G", r); ca[f"I{r}"] = lk("H", r)
calc = {
    10: ("Anzahl LF", '=COUNTIF(B3:B5,"?*")'),
    11: ("LF verschieden", '=SUMPRODUCT((B3:B5<>"")/COUNTIF(B3:B5,B3:B5&""))'),
    12: ("Kernfächer unter LF", "=SUM(E3:E5)"),
    13: ("Deutsch muss mündlich", '=IF(COUNTIF(B3:B5,"Deutsch")=0,1,0)'),
    14: ("Mathe muss mündlich", '=IF(COUNTIF(B3:B5,"Mathematik")=0,1,0)'),
    15: ("AF I abgedeckt (LF+Pflicht-mdl.)", '=IF(OR(COUNTIF(D3:D5,"I")>0,B13=1),1,0)'),
    16: ("AF II abgedeckt", '=IF(COUNTIF(D3:D5,"II")>0,1,0)'),
    17: ("AF III abgedeckt", '=IF(OR(COUNTIF(D3:D5,"III")>0,B14=1),1,0)'),
    18: ("offene Aufgabenfelder", "=3-B15-B16-B17"),
    19: ("freie mündl. Plätze", "=2-B13-B14"),
    20: ("Schritt 1 gültig", "=AND(B10=3,B11=3,B12>=2,B18<=B19)"),
    21: ("Anzahl mündl.", '=COUNTIF(B6:B7,"?*")'),
    22: ("Prüfungsfächer verschieden", '=SUMPRODUCT((B3:B7<>"")/COUNTIF(B3:B7,B3:B7&""))'),
    23: ("Deutsch Prüfungsfach", '=COUNTIF(B3:B7,"Deutsch")>0'),
    24: ("Mathe Prüfungsfach", '=COUNTIF(B3:B7,"Mathematik")>0'),
    25: ("AF I in Prüfung", '=COUNTIF(D3:D7,"I")>0'),
    26: ("AF II in Prüfung", '=COUNTIF(D3:D7,"II")>0'),
    27: ("AF III in Prüfung", '=COUNTIF(D3:D7,"III")>0'),
    28: ("mündl. nicht zulässig", '=COUNTIF(G6:G7,"nein")'),
    29: ("mündl. bedingt", '=COUNTIF(G6:G7,"bedingt")'),
    30: ("Anzahl BLL", '=COUNTIF(C6:C7,"BLL")'),
    31: ("LF bedingt", '=COUNTIF(F3:F5,"bedingt")'),
    32: ("Wirtschaft ist LF", '=COUNTIF(B3:B5,"Wirtschaft")>0'),
    33: ("Fremdsprachen mit 4 Pflichtkursen", f'=COUNTIFS({R("C")},"Fremdsprache",{R("Q")},">=4")'),
    34: ("Naturwiss. mit 4 Pflichtkursen", f'=COUNTIFS({R("C")},"Naturwissenschaft",{R("Q")},">=4")'),
    35: ("NwT/Informatik mit 4 Pflichtkursen", f'=COUNTIFS({R("C")},"NwT",{R("Q")},">=4")+COUNTIFS({R("C")},"Informatik",{R("Q")},">=4")'),
    36: ("FS/NW-Regel erfüllt", "=AND(B33>=1,B34>=1,OR(B33>=2,B34+MIN(B35,1)>=2))"),
    37: ("dritte FS/NW nötig", "=AND(MAX(B33,1)<2,MAX(B34,1)+MIN(B35,1)<2)"),
    38: ("Religion/Ethik belegt", f'=SUMIF({R("C")},"Religion/Ethik",{R("O")})>0'),
    39: ("Kunst/Musik eingebracht", f'=SUMIF({R("C")},"Kunst/Musik",{R("Q")})>=2'),
    40: ("Ø Wochenstunden", f'=SUM({R("P")})'),
    41: ("Kurse gesamt", f'=SUM({R("O")})'),
    42: ("Basiskurse (ohne LF)", f'=B41-SUMIF({R("J")},1,{R("O")})'),
    43: ("anrechnungspflichtige Kurse", f'=SUM({R("Q")})'),
    44: ("belegt, aber nicht angeboten", f'=COUNTIFS({R("S")},1,{R("G")},"nein")'),
    45: ("Hinweise mündl.", '=IF(G6="bedingt",B6&": "&I6&"   ","")&IF(G7="bedingt",B7&": "&I7,"")'),
    46: ("Hinweise LF", '=IF(F3="bedingt",B3&": "&I3&"   ","")&IF(F4="bedingt",B4&": "&I4&"   ","")&IF(F5="bedingt",B5&": "&I5,"")'),
    47: ("Text FS/NW", '=IF(B36,"✓ erfüllt","Es fehlt noch: "&IF(B33=0,"eine Fremdsprache;  ","")&IF(B34=0,"eine Naturwissenschaft (Bio, Chemie oder Physik);  ","")&IF(B37,"eine zweite Fremdsprache ODER eine zweite Naturwissenschaft / NwT / Informatik",""))'),
}
for r, (lab, fo) in calc.items():
    ca[f"A{r}"] = lab; ca[f"B{r}"] = fo
for row in ca.iter_rows():
    for c in row:
        if c.font.bold is not True:
            c.font = font()
ca.column_dimensions["A"].width = 34; ca.column_dimensions["B"].width = 24
ca.sheet_state = "hidden"

# ---------------- Wahlplaner ----------------
for col, w in {"A": 40, "B": 30, "C": 9, "D": 58, "E": 3, "F": 30, "G": 40, "H": 9, "I": 9, "J": 13}.items():
    wp.column_dimensions[col].width = w

wp.merge_cells("A1:J1")
wp["A1"] = "Kurswahl-Planer Abitur 2028 · Baden-Württemberg (allgemein bildendes Gymnasium)"
wp["A1"].font = font(bold=True, size=16, color=NAVY)
wp.row_dimensions[1].height = 28
wp.merge_cells("A2:J2")
wp["A2"] = ("Gelbe Felder per Dropdown ausfüllen – alles andere rechnet automatisch. Vorausgefüllt ist das Wahlbeispiel „Hanna“ "
            "aus dem Leitfaden (S. 19): einfach überschreiben. Grundlage: Leitfaden Abitur 2028, Kapitel 1. Verbindlich ist nur die AGVO.")
wp["A2"].font = font(size=9, italic=True, color="595959"); wp["A2"].alignment = WRAP
wp.row_dimensions[2].height = 28

def label(r, text, bold=False):
    c = wp.cell(row=r, column=1, value=text); c.font = font(bold=bold); c.alignment = WRAP; c.border = BOX
def inp(r, value, dv):
    c = wp.cell(row=r, column=2, value=value); c.fill = F_INPUT; c.font = font(bold=True); c.border = BOX
    c.alignment = Alignment(vertical="center"); dv.add(f"B{r}")
def out(r, formula, c1=2, c2=4, **fk):
    wp.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    c = wp.cell(row=r, column=c1, value=formula); c.font = font(**fk); c.alignment = WRAP
    for cc in range(c1, c2 + 1):
        wp.cell(row=r, column=cc).border = BOX
def lookup(col, r):
    return f'=IF($B{r}="","",IFERROR(INDEX({R(col)},MATCH($B{r},{R("A")},0))&"",""))'

def dv_for(key, title, prompt):
    dv = DataValidation(type="list", formula1=list_ref[key], allow_blank=True, showErrorMessage=True,
                        errorTitle="Ungültige Auswahl", error="Bitte ein Fach aus der Liste wählen.",
                        promptTitle=title, prompt=prompt, showInputMessage=True)
    wp.add_data_validation(dv); return dv

dv_lf = dv_for("LF", "Leistungsfach", "Fach aus der Liste wählen")
dv_md = dv_for("Mdl", "Mündliche Prüfung", "Basisfach, mündlich prüfbares Wahlfach oder besondere Lernleistung")
dv_re = dv_for("RelEthik", "Religion oder Ethik", "Eins von beiden ist Pflicht (leer lassen, wenn schon LF)")
dv_km = dv_for("KuMu", "Kunst oder Musik", "Eins von beiden ist Pflicht (leer lassen, wenn schon LF)")
dv_fn = dv_for("FSNW", "Fremdsprache / Naturwiss.", "Nur wählen, was die Zeile darunter als fehlend meldet")
dv_wa = dv_for("Wahl", "Weiteres Fach", "Wahlbereich, AG, Seminarkurs oder freiwillige Fächer")

# Schritt 1
section(wp, 4, "SCHRITT 1 – Leistungsfächer (5-stündig, schriftliche Prüfung)")
example_lf = ["Mathematik", "Physik", "Biologie"]
for k in range(3):
    r = 5 + k
    label(r, f"Leistungsfach {k + 1}")
    inp(r, example_lf[k], dv_lf)
    c = wp.cell(row=r, column=3, value=f'=IF($B{r}="","","AF "&IFERROR(INDEX({R("B")},MATCH($B{r},{R("A")},0)),""))')
    c.font = font(color="595959"); c.alignment = CENTER; c.border = BOX
    c = wp.cell(row=r, column=4, value=lookup("H", r)); c.font = font(size=9, color="595959"); c.alignment = WRAP; c.border = BOX
    wp.row_dimensions[r].height = 26

section(wp, 9, "Was folgt aus deinen Leistungsfächern?")
label(10, "Muss mündlich geprüft werden")
out(10, '=IF(Calc!B10=0,"",IF(Calc!B13+Calc!B14=0,"– nichts (Deutsch und Mathe sind schon Leistungsfächer)",'
        'IF(Calc!B13=1,"Deutsch","")&IF(Calc!B13+Calc!B14=2," und ","")&IF(Calc!B14=1,"Mathematik","")))', bold=True)
label(11, "Muss mündlich zusätzlich abgedeckt werden")
out(11, '=IF(Calc!B10<3,"",IF(Calc!B18=0,"– nichts, alle drei Aufgabenfelder sind schon abgedeckt",'
        '"Aufgabenfeld II (gesellschaftswiss.): Geschichte, Gemeinschaftskunde, Geographie, Wirtschaft, Religionslehre oder Ethik"))', bold=True)
label(12, "Frei wählbare mündliche Prüfungen")
out(12, '=IF(Calc!B10<3,"",MAX(0,Calc!B19-Calc!B18)&" von 2")', bold=True)
label(13, "Ergebnis Schritt 1", bold=True)
out(13, '=IF(Calc!B10<3,"Bitte drei Leistungsfächer auswählen",IF(Calc!B20,"✓ Diese Kombination ist möglich",'
        '"✗ Nicht möglich – "&IF(Calc!B11<3,"ein Fach ist doppelt gewählt",IF(Calc!B12<2,'
        '"mindestens zwei LF müssen aus Deutsch, Mathe, Fremdsprache oder Naturwissenschaft sein",'
        '"ohne Deutsch und Mathe als LF muss das dritte LF gesellschaftswissenschaftlich sein (sonst ist kein Platz für Aufgabenfeld II)"))))',
    bold=True)
wp.row_dimensions[11].height = 28; wp.row_dimensions[13].height = 28

# Schritt 2
section(wp, 15, "SCHRITT 2 – Mündliche Prüfungsfächer")
example_md = ["Deutsch", "Ethik"]
for k in range(2):
    r = 16 + k
    label(r, f"Mündliches Prüfungsfach {k + 1}")
    inp(r, example_md[k], dv_md)
    c = wp.cell(row=r, column=3, value=f'=IF($B{r}="","","AF "&IFERROR(INDEX({R("B")},MATCH($B{r},{R("A")},0)),""))')
    c.font = font(color="595959"); c.alignment = CENTER; c.border = BOX
    c = wp.cell(row=r, column=4, value=lookup("H", r)); c.font = font(size=9, color="595959"); c.alignment = WRAP; c.border = BOX
    wp.row_dimensions[r].height = 26

# Schritt 3
section(wp, 19, "SCHRITT 3 – Basisfächer & Wahlbereich")
label(20, "Automatisch belegt (falls nicht LF)")
out(20, "Deutsch, Mathematik, Geschichte (je 4 Kurse) · Geographie + Gemeinschaftskunde (je 2 Kurse) · Sport", size=9, color="595959")
rows3 = [(21, "Religionslehre oder Ethik", "Ethik", dv_re),
         (22, "Bildende Kunst oder Musik", "Musik", dv_km),
         (23, "Pflicht: Fremdsprache / Naturwiss. 1", "Englisch", dv_fn),
         (24, "Pflicht: Fremdsprache / Naturwiss. 2", None, dv_fn),
         (25, "Pflicht: Fremdsprache / Naturwiss. 3", None, dv_fn)]
for r, lab, ex, dv in rows3:
    label(r, lab); inp(r, ex, dv)
    c = wp.cell(row=r, column=3, value=lookup("B", r)); c.alignment = CENTER; c.border = BOX
    c.value = f'=IF($B{r}="","","AF "&IFERROR(INDEX({R("B")},MATCH($B{r},{R("A")},0)),""))'
    c.font = font(color="595959")
    hint = {21: "Pflicht über 4 Halbjahre – leer lassen, wenn schon LF",
            22: "Pflicht über 4 Halbjahre, 2 Kurse zählen fürs Abi – leer lassen, wenn schon LF",
            23: "Nur nötig, wenn unten „Es fehlt noch …“ steht",
            24: "Nur nötig, wenn unten „Es fehlt noch …“ steht",
            25: "Nur nötig, wenn deine LF weder Fremdsprache noch Naturwiss. enthalten (z. B. D + M + Geschichte)"}[r]
    c = wp.cell(row=r, column=4, value=hint); c.font = font(size=9, color="595959"); c.alignment = WRAP; c.border = BOX
label(26, "Fremdsprachen / Naturwissenschaften")
out(26, "=Calc!B47", bold=True)
wp.row_dimensions[26].height = 28
for k in range(4):
    r = 27 + k
    label(r, f"Weiteres Fach / Wahlbereich {k + 1}")
    inp(r, "Vertiefungskurs Mathematik" if k == 0 else None, dv_wa)
    c = wp.cell(row=r, column=3, value=f'=IF($B{r}="","","AF "&IFERROR(INDEX({R("B")},MATCH($B{r},{R("A")},0)),""))')
    c.font = font(color="595959"); c.alignment = CENTER; c.border = BOX
    c = wp.cell(row=r, column=4, value=lookup("H", r)); c.font = font(size=9, color="595959"); c.alignment = WRAP; c.border = BOX

# Regelcheck
section(wp, 32, "REGELCHECK")
wp.merge_cells("A33:D33")
wp["A33"] = ('=IF(COUNTIF(B34:B48,"✗")>0,"✗ Noch nicht gültig – siehe rote Punkte",IF(COUNTIF(B34:B48,"⚠")>0,'
             '"✓ Gültig – die ⚠-Hinweise bitte mit dem Oberstufenberater klären","✓ Deine Wahl erfüllt alle Regeln des Leitfadens"))')
wp["A33"].font = font(bold=True, size=12); wp["A33"].alignment = Alignment(vertical="center", indent=1)
wp.row_dimensions[33].height = 26
rules = [
    ("Drei verschiedene Leistungsfächer",
     '=IF(AND(Calc!B10=3,Calc!B11=3),"✓","✗")',
     '=IF(Calc!B10<3,"Noch "&(3-Calc!B10)&" Leistungsfach/-fächer auswählen",IF(Calc!B11<3,"Ein Fach ist doppelt gewählt","OK"))'),
    ("Mind. 2 LF aus Deutsch, Mathe, Fremdsprache, Naturwiss.",
     '=IF(Calc!B12>=2,"✓","✗")', '="Aktuell "&Calc!B12&" deiner LF aus dieser Gruppe"'),
    ("Deutsch und Mathematik sind Prüfungsfächer",
     '=IF(AND(Calc!B23,Calc!B24),"✓","✗")',
     '=IF(AND(Calc!B23,Calc!B24),"OK","Fehlt noch als Prüfungsfach: "&IF(Calc!B23,"","Deutsch  ")&IF(Calc!B24,"","Mathematik"))'),
    ("Alle drei Aufgabenfelder in den 5 Prüfungsfächern",
     '=IF(AND(Calc!B25,Calc!B26,Calc!B27),"✓","✗")',
     '=IF(AND(Calc!B25,Calc!B26,Calc!B27),"OK","Fehlt: "&IF(Calc!B25,"","AF I (sprachlich)  ")&IF(Calc!B26,"","AF II (gesellschaftswiss.)  ")&IF(Calc!B27,"","AF III (math.-naturwiss.)"))'),
    ("Zwei verschiedene mündliche Fächer, keins davon LF",
     '=IF(AND(Calc!B21=2,Calc!B22=5),"✓","✗")',
     '=IF(Calc!B21<2,"Noch "&(2-Calc!B21)&" mündliche(s) Prüfungsfach/-fächer wählen",IF(Calc!B22<5,"Ein mündliches Fach ist doppelt oder schon Leistungsfach","OK"))'),
    ("Mündliche Fächer sind zulässig",
     '=IF(Calc!B28>0,"✗",IF(Calc!B29>0,"⚠","✓"))',
     '=IF(Calc!B28>0,"Dieses Wahlfach kann nicht mündlich geprüft werden",IF(Calc!B29>0,"Voraussetzung prüfen – "&Calc!B45,"OK"))'),
    ("Höchstens eine besondere Lernleistung",
     '=IF(Calc!B30<=1,"✓","✗")',
     '=IF(Calc!B30=1,"Ersetzt eine mündliche Prüfung und zählt 4-fach in Block II",IF(Calc!B30>1,"Nur eine mündliche Prüfung darf ersetzt werden","OK"))'),
    ("Voraussetzungen der Leistungsfächer",
     '=IF(Calc!B31>0,"⚠","✓")',
     '=IF(Calc!B31>0,Calc!B46,"Fremdsprachen als LF müssen spätestens ab Klasse 8 begonnen sein")'),
    ("Je 4 Kurse in 1 FS + 1 NW, dazu 2. FS oder 2. NW",
     '=IF(Calc!B36,"✓","✗")', "=Calc!B47"),
    ("Religionslehre oder Ethik belegt",
     '=IF(Calc!B38,"✓","✗")', '=IF(Calc!B38,"OK","Oben bei „Religionslehre oder Ethik“ auswählen")'),
    ("Bildende Kunst oder Musik belegt",
     '=IF(Calc!B39,"✓","✗")', '=IF(Calc!B39,"OK","Oben bei „Bildende Kunst oder Musik“ auswählen")'),
    ("Ø mindestens 32 Wochenstunden pro Halbjahr",
     '=IF(Calc!B40>=32,"✓","✗")',
     '="Ø "&ROUND(Calc!B40,1)&" Std."&IF(Calc!B40<32," – es fehlen "&ROUND(32-Calc!B40,1)&" Std. → weiteres Fach im Wahlbereich wählen","")'),
    ("Mind. 30 Kurse in Basisfächern (ohne LF)",
     '=IF(Calc!B42>=30,"✓","✗")',
     '=Calc!B42&" Basiskurse"&IF(Calc!B42<30," – es fehlen "&(30-Calc!B42)&" → weiteres Fach wählen","")'),
    ("Höchstens 40 anrechnungspflichtige Kurse",
     '=IF(Calc!B43<=40,"✓","✗")',
     '=IF(Calc!B43<=40,Calc!B43&" Pflichtkurse für Block I – die übrigen "&(40-Calc!B43)&" Kurse suchst du dir am Ende selbst aus (die besten)",Calc!B43&" Pflichtkurse – zu viele, anderes mündliches Fach wählen")'),
    ("Alle Fächer an deiner Schule angeboten",
     '=IF(Calc!B44=0,"✓","⚠")',
     '=IF(Calc!B44=0,"Laut Spalte „Angeboten“ im Blatt Fächer",Calc!B44&" gewähltes Fach/Fächer ist im Blatt „Fächer“ als nicht angeboten markiert")'),
]
for k, (lab, st, det) in enumerate(rules):
    r = 34 + k
    label(r, lab)
    c = wp.cell(row=r, column=2, value=st); c.font = font(bold=True, size=12); c.alignment = CENTER; c.border = BOX
    wp.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    c = wp.cell(row=r, column=3, value=det); c.font = font(size=9); c.alignment = WRAP
    for cc in (3, 4):
        wp.cell(row=r, column=cc).border = BOX
    wp.row_dimensions[r].height = 28

green = dict(fill=fill("C6EFCE"), font=Font(name=FONT, color="006100", bold=True))
red = dict(fill=fill("FFC7CE"), font=Font(name=FONT, color="9C0006", bold=True))
amber = dict(fill=fill("FFEB9C"), font=Font(name=FONT, color="9C5700", bold=True))
wp.conditional_formatting.add("B34:B48", CellIsRule(operator="equal", formula=['"✓"'], **green))
wp.conditional_formatting.add("B34:B48", CellIsRule(operator="equal", formula=['"✗"'], **red))
wp.conditional_formatting.add("B34:B48", CellIsRule(operator="equal", formula=['"⚠"'], **amber))
for rng, ref in (("B13:D13", "$B$13"), ("A33:D33", "$A$33"), ("B26:D26", "$B$26")):
    wp.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({ref},1)="✗"'], **red))
    wp.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(LEFT({ref},1)="✓",ISNUMBER(SEARCH("⚠",{ref})))'], **amber))
    wp.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({ref},1)="✓"'], **green))
wp.conditional_formatting.add("B26:D26", FormulaRule(formula=['LEFT($B$26,1)="E"'], **red))

# Belegungsübersicht rechts
section(wp, 4, "DEINE BELEGUNG (automatisch)", 6, 10)
for i, h in enumerate(["Fach", "Rolle", "Ø Std./HJ", "Kurse belegt", "davon anrech-nungspflichtig"], 6):
    c = wp.cell(row=5, column=i, value=h); c.font = font(bold=True); c.fill = F_SUB; c.alignment = CENTER; c.border = BOX
wp.row_dimensions[5].height = 28
for r in range(6, 30):
    wp[f"F{r}"] = f'=IFERROR(INDEX({R("A")},MATCH(ROW()-5,{R("T")},0)),"")'
    wp[f"G{r}"] = f'=IF($F{r}="","",INDEX({R("R")},MATCH($F{r},{R("A")},0)))'
    wp[f"H{r}"] = f'=IF($F{r}="","",INDEX({R("P")},MATCH($F{r},{R("A")},0)))'
    wp[f"I{r}"] = f'=IF($F{r}="","",INDEX({R("O")},MATCH($F{r},{R("A")},0)))'
    wp[f"J{r}"] = f'=IF($F{r}="","",INDEX({R("Q")},MATCH($F{r},{R("A")},0)))'
    for col in "FGHIJ":
        c = wp[f"{col}{r}"]; c.font = font(size=9); c.border = BOX
        c.alignment = Alignment(vertical="center", horizontal="left" if col in "FG" else "center")
    for col in "HIJ":
        wp[f"{col}{r}"].number_format = '0.0#;-0.0#;"–"' if col == "H" else '0;-0;"–"'
wp.conditional_formatting.add("F6:J29", FormulaRule(formula=['LEFT($G6,4)="Leis"'], fill=fill("DDEBF7")))
kz = [(31, "Ø Wochenstunden pro Halbjahr (mind. 32)", "=Calc!B40", "0.0"),
      (32, "Kurse gesamt (inkl. Leistungsfächer)", "=Calc!B41", "0"),
      (33, "Kurse in Basisfächern (mind. 30)", "=Calc!B42", "0"),
      (34, "Anrechnungspflichtige Kurse (max. 40)", "=Calc!B43", "0"),
      (35, "Frei wählbare Kurse für Block I", "=MAX(0,40-Calc!B43)", "0")]
section(wp, 30, "KENNZAHLEN", 6, 10)
for r, lab, fo, nf in kz:
    wp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
    c = wp.cell(row=r, column=6, value=lab); c.font = font(); c.border = BOX
    for cc in range(6, 10):
        wp.cell(row=r, column=cc).border = BOX
    c = wp.cell(row=r, column=10, value=fo); c.font = font(bold=True); c.alignment = CENTER; c.border = BOX
    c.number_format = nf
wp.merge_cells("F37:J40")
wp["F37"] = ("Block I: Genau 40 Kurse zählen. Die anrechnungspflichtigen sind fest, den Rest wählst du "
             "nach dem 4. Halbjahr selbst (am besten die stärksten Kurse). Welche zwei Leistungsfächer doppelt zählen, "
             "entscheidest du auch erst dann.")
wp["F37"].font = font(size=9, italic=True, color="595959"); wp["F37"].alignment = Alignment(wrap_text=True, vertical="top")
wp.freeze_panes = "A4"

# ---------------- Kombinationen ----------------
info = {r[0]: r for r in F}
lf_subjects = [r[0] for r in F if r[3] in ("ja", "bedingt")]
CORE = {"Deutsch", "Mathematik", "Fremdsprache", "Naturwissenschaft"}
short = {"Deutsch": "Deutsch", "Mathematik": "Mathe", "Fremdsprache": "Fremdsprache", "Naturwissenschaft": "Naturwiss.",
         "Gesellschaft": "Gesellschaftswiss.", "Religion/Ethik": "Gesellschaftswiss.", "Kunst/Musik": "Kunst/Musik",
         "Sport": "Sport", "NwT": "NwT", "Informatik": "Informatik"}
combos = []
for trip in combinations(lf_subjects, 3):
    cats = [info[s][2] for s in trip]
    if sum(c in CORE for c in cats) < 2:
        continue
    fD = "Deutsch" not in trip; fM = "Mathematik" not in trip
    afs = {info[s][1] for s in trip}
    cov = {a for a in afs if a in ("I", "II", "III")}
    if fD: cov.add("I")
    if fM: cov.add("III")
    open_ = {"I", "II", "III"} - cov
    free = 2 - fD - fM
    if len(open_) > free:
        continue
    forced = " + ".join([x for x, f in (("Deutsch", fD), ("Mathematik", fM)) if f]) or "–"
    need = "Aufgabenfeld II (Gesch., GK, Geo, Wirtschaft, Religion/Ethik)" if "II" in open_ else "–"
    hints = []
    for s in trip:
        if info[s][3] == "bedingt": hints.append(f"{s}: {info[s][7].split(';')[0]}")
        if s == "Wirtschaft": hints.append("Wirtschaft: Geo und GK nur je 1 Pflichtkurs")
        if s == "Sport": hints.append("Sport: kein Aufgabenfeld, fachpraktische Prüfung")
    muster = " + ".join(sorted((short[c] for c in cats), key=lambda x: ["Deutsch", "Mathe", "Fremdsprache", "Naturwiss.", "Gesellschaftswiss.", "Kunst/Musik", "Sport", "NwT", "Informatik"].index(x)))
    combos.append((trip, muster, forced, need, free - len(open_), "; ".join(hints)))

ko.merge_cells("A1:J1")
ko["A1"] = f"Alle {len(combos)} möglichen Leistungsfach-Kombinationen"
ko["A1"].font = font(bold=True, size=14, color=NAVY)
ko.merge_cells("A2:J2")
ko["A2"] = ("Filtern: Pfeil in der Kopfzeile → z. B. in „Fächer“ Textfilter „enthält Physik“, oder in „An meiner Schule?“ nur „ja“. "
            "Die Spalte „An meiner Schule?“ richtet sich nach Spalte G im Blatt „Fächer“. Die Liste berücksichtigt die Regeln zu Leistungsfächern "
            "und Prüfungsfächern (S. 7 und 9–11) – ob die Schule den Kurs tatsächlich einrichtet, entscheidet die Schulleitung.")
ko["A2"].font = font(size=9, italic=True, color="595959"); ko["A2"].alignment = WRAP
ko.row_dimensions[2].height = 40
kh = ["Nr.", "LF 1", "LF 2", "LF 3", "Fächer", "Muster", "Muss mündlich", "Mündlich zusätzlich abdecken",
      "Frei wählbare mündl. Prüfungen", "Hinweise", "An meiner Schule?"]
for i, h in enumerate(kh, 1):
    c = ko.cell(row=4, column=i, value=h); c.font = font(bold=True, color="FFFFFF"); c.fill = F_HEAD
    c.alignment = CENTER; c.border = BOX
ko.row_dimensions[4].height = 30
for n, (trip, muster, forced, need, free, hints) in enumerate(combos, 1):
    r = 4 + n
    vals = [n, *trip, ", ".join(trip), muster, forced, need, free, hints]
    for i, v in enumerate(vals, 1):
        c = ko.cell(row=r, column=i, value=v); c.font = font(size=9)
        c.alignment = Alignment(vertical="center", horizontal="center" if i in (1, 9) else "left")
    chk = "*".join(f'(INDEX({R("G")},MATCH({col}{r},{R("A")},0))="ja")' for col in "BCD")
    c = ko.cell(row=r, column=11, value=f'=IF({chk},"ja","nein")'); c.font = font(size=9); c.alignment = CENTER
last_k = 4 + len(combos)
ko.auto_filter.ref = f"A4:K{last_k}"
ko.freeze_panes = "B5"
for col, w in zip("ABCDEFGHIJK", [6, 15, 15, 15, 40, 38, 22, 34, 12, 48, 11]):
    ko.column_dimensions[col].width = w
ko.conditional_formatting.add(f"K5:K{last_k}", CellIsRule(operator="equal", formula=['"nein"'], fill=fill("F2F2F2"), font=Font(name=FONT, color="A6A6A6")))

# ---------------- Regeln ----------------
rg.column_dimensions["A"].width = 30; rg.column_dimensions["B"].width = 95; rg.column_dimensions["C"].width = 12
rg["A1"] = "Die Wahlregeln auf einen Blick"; rg["A1"].font = font(bold=True, size=14, color=NAVY)
regeln = [
    ("Leistungsfächer", "3 Leistungsfächer, je 5 Std./Woche über 4 Halbjahre (12 Kurse). Mindestens 2 davon aus Deutsch, Mathematik, einer Fremdsprache (ab Kl. 8) oder einer Naturwissenschaft.", "S. 7"),
    ("Ohne D und M als LF", "Wenn weder Deutsch noch Mathe LF ist, muss das dritte LF aus dem gesellschaftswissenschaftlichen Aufgabenfeld kommen.", "S. 7"),
    ("Prüfungsfächer", "5 Prüfungsfächer: 3 schriftlich (= die LF), 2 mündlich. Deutsch und Mathe müssen dabei sein, alle drei Aufgabenfelder müssen abgedeckt sein.", "S. 9"),
    ("Mündliche Fächer", "Basisfächer des Pflichtbereichs oder aus dem Wahlbereich: VK Mathematik, VK Sprache, Informatik (AG ab EP), Literatur und Theater, spät beginnende Fremdsprache (ab EP). Geo/GK nur bei 4 Halbjahren Belegung.", "S. 9"),
    ("Besondere Lernleistung", "Seminarkurs oder z. B. Wettbewerbsarbeit (Jugend forscht) kann eine mündliche Prüfung ersetzen (nicht Deutsch/Mathe), wenn alle Aufgabenfelder abgedeckt bleiben. Zählt dann 4-fach in Block II – oder 2-fach in Block I.", "S. 9, 16"),
    ("Pflicht-Basisfächer", "Durchgehend 4 Halbjahre (falls nicht LF): Deutsch, Mathe, eine Fremdsprache, eine Naturwissenschaft, eine weitere FS oder NW (oder NwT), Geschichte, Religion oder Ethik, Bildende Kunst oder Musik, Sport. Geographie und Gemeinschaftskunde je 2 Kurse.", "S. 7"),
    ("Stunden", "Basisfächer D, M, Fremdsprachen, Naturwissenschaften, NwT: 3-stündig, alle anderen 2-stündig. Insgesamt mindestens 30 Basiskurse und im Schnitt mind. 32 Wochenstunden pro Halbjahr.", "S. 7"),
    ("Wirtschaft als LF", "Dann in Geographie und Gemeinschaftskunde nur je der erste Kurs Pflicht. Für eine mündliche Prüfung in Geo/GK alle 4 Kurse belegen.", "S. 16"),
    ("Block I", "Genau 40 Kurse: alle 12 LF-Kurse (2 LF doppelt gewichtet), D, M, Geschichte (je 4), mind. 4 in einer FS und einer NW (und in 2 FS oder 2 NW), die Pflichtkurse Geo/GK, 2 Kurse BK oder Musik, die mündlichen Prüfungsfächer. Den Rest wählst du selbst. Max. 600 Punkte, mind. 200.", "S. 12–13"),
    ("Block II", "5 Prüfungsfächer, je 4-fach gewertet: max. 300 Punkte, mind. 100. In 3 Fächern (darunter 2 LF) jeweils mind. 20 Punkte.", "S. 13, 20"),
    ("Bestehen", "Höchstens 8 unterpunktete Kurse (unter 5 Punkte), davon höchstens 3 in LF; kein belegpflichtiger Kurs mit 0 Punkten. Kein Ausgleich zwischen Block I und II.", "S. 20"),
    ("Kurswechsel", "Nach der Wahl nur in begründeten Ausnahmefällen innerhalb von 2 Wochen nach Beginn einer Jahrgangsstufe – Entscheidung der Schulleitung.", "S. 6"),
]
for i, h in enumerate(["Thema", "Regel", "Leitfaden"], 1):
    c = rg.cell(row=3, column=i, value=h); c.font = font(bold=True, color="FFFFFF"); c.fill = F_HEAD; c.border = BOX
for k, (a, b, s) in enumerate(regeln):
    r = 4 + k
    for i, v in enumerate((a, b, s), 1):
        c = rg.cell(row=r, column=i, value=v); c.font = font(bold=(i == 1)); c.alignment = WRAP; c.border = BOX
    rg.row_dimensions[r].height = 42
r = 5 + len(regeln)
rg.cell(row=r, column=1, value="Quelle").font = font(bold=True)
rg.cell(row=r, column=2, value="Leitfaden für die gymnasiale Oberstufe, Abitur 2028, Ministerium für Kultus, Jugend und Sport BW. "
        "Diese Tabelle ist eine Planungshilfe – rechtlich verbindlich ist nur die Abiturverordnung (AGVO). Im Zweifel: Oberstufenberatung.").font = font(size=9)
rg.cell(row=r, column=2).alignment = WRAP; rg.row_dimensions[r].height = 30

wp.row_dimensions[20].height = 26
for ws in (wp, ko, fa, rg):
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print("combos", len(combos), "subjects", N)
