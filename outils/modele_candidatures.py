"""Génère src/modeles/suivi-candidatures-stage.xlsx (modèle vide, prêt à remplir).
Lancer : python3 outils/modele_candidatures.py  (openpyxl requis). Les formules sont écrites en anglais
dans le fichier : Excel les affiche en français (SI, NB.SI, AUJOURDHUI…)."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo, TableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
import datetime, sys

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/suivi-candidatures-stage.xlsx"
VERT = "147347"; GRIS = "6B7280"
STATUTS = ["À envoyer", "Envoyée", "Relancée", "Entretien", "Acceptée", "Refusée"]
N = 40  # lignes prêtes à remplir

wb = Workbook()
# ---------- Mode d'emploi ----------
me = wb.active; me.title = "Mode d'emploi"; me.sheet_view.showGridLines = False
me.column_dimensions["A"].width = 3; me.column_dimensions["B"].width = 100
me["B2"] = "Suivi des candidatures de stage"; me["B2"].font = Font(size=18, bold=True, color=VERT)
me["B3"] = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/suivi-candidatures-stage-excel/"
me["B3"].font = Font(size=9, color=GRIS)
lignes = [
    ("Comment l'utiliser", None),
    ("1. Feuille « Candidatures » : une ligne par entreprise contactée.", None),
    ("2. Tapez la date d'envoi : la date de relance (10 jours plus tard) se calcule seule.", None),
    ("3. Choisissez le statut dans la liste déroulante : la ligne se colore.", None),
    ("4. La colonne « À faire » vous dit quoi faire : Relancer, Préparer l'entretien…", None),
    ("5. Feuille « Bilan » : le nombre de candidatures par statut et votre taux de réponse.", None),
    ("Astuces", None),
    ("• Pour ajouter des lignes, tapez simplement sous le tableau : il s'agrandit tout seul.", None),
    ("• Cliquez sur la flèche d'un titre de colonne pour trier ou filtrer (par exemple : seulement « Entretien »).", None),
    ("• Changez le délai de relance dans la feuille « Bilan », cellule B12.", None),
    ("Vous pouvez supprimer cette feuille quand vous n'en avez plus besoin.", None),
]
r = 5
for t, _ in lignes:
    c = me.cell(row=r, column=2, value=t)
    if t in ("Comment l'utiliser", "Astuces"):
        c.font = Font(size=12, bold=True); r += 0
    elif t.startswith("Vous pouvez"):
        c.font = Font(italic=True, color=GRIS)
    else:
        c.font = Font(size=11, color="374151")
    r += 2 if t in ("Comment l'utiliser", "Astuces") else 1
    if t.startswith("5.") or t.startswith("• Changez"): r += 1
me.sheet_properties.tabColor = "9CA3AF"

# ---------- Candidatures ----------
ws = wb.create_sheet("Candidatures"); ws.sheet_properties.tabColor = VERT
cols = [("Entreprise", 24), ("Poste", 24), ("Ville", 14), ("Contact", 20), ("E-mail ou site", 26),
        ("Envoyée le", 12), ("Relance le", 12), ("Statut", 13), ("Entretien le", 13), ("À faire", 20), ("Notes", 34)]
for i, (n, w) in enumerate(cols, 1):
    ws.cell(row=1, column=i, value=n)
    ws.column_dimensions[chr(64 + i)].width = w
T = "Candidatures"
ROW = lambda c: f"{T}[[#This Row],[{c}]]"
f_relance = f'=IF({ROW("Envoyée le")}="","",{ROW("Envoyée le")}+DelaiRelance)'
f_afaire = (f'=IF({ROW("Entreprise")}="","",IF({ROW("Statut")}="À envoyer","Envoyer",'
            f'IF(AND(OR({ROW("Statut")}="Envoyée",{ROW("Statut")}="Relancée"),{ROW("Relance le")}<>"",TODAY()>={ROW("Relance le")}),"Relancer",'
            f'IF({ROW("Statut")}="Entretien","Préparer l\'entretien",IF({ROW("Statut")}="Acceptée","Signer la convention","")))))')
for r in range(2, N + 2):
    ws.cell(row=r, column=7, value=f_relance)
    ws.cell(row=r, column=10, value=f_afaire)
    for c in (6, 7, 9):
        ws.cell(row=r, column=c).number_format = "dd/mm/yyyy"
    ws.cell(row=r, column=11).alignment = Alignment(wrap_text=True, vertical="top")
tab = Table(displayName=T, ref=f"A1:K{N+1}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium7", showRowStripes=True)
tab._initialise_columns()
for col, (n, _) in zip(tab.tableColumns, cols):  # noms réels (sinon « Column1… » : Excel doit réparer le fichier)
    col.name = n
tab.tableColumns[6].calculatedColumnFormula = TableFormula(attr_text=f_relance[1:])
tab.tableColumns[9].calculatedColumnFormula = TableFormula(attr_text=f_afaire[1:])
ws.add_table(tab)
ws.freeze_panes = "B2"
ws.row_dimensions[1].height = 22
dv = DataValidation(type="list", formula1='"' + ",".join(STATUTS) + '"', allow_blank=True,
                    showErrorMessage=True, errorTitle="Statut", error="Choisissez un statut dans la liste.")
dv.add(f"H2:H{N+1}"); ws.add_data_validation(dv)
dvd = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True,
                     showErrorMessage=True, errorTitle="Date", error="Tapez une date, par exemple 15/01/2027.")
dvd.add(f"F2:F{N+1}"); dvd.add(f"I2:I{N+1}"); ws.add_data_validation(dvd)
rng = f"A2:K{N+1}"
def regle(formule, fond, police=None, gras=False):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formule], stopIfTrue=True,
        fill=PatternFill("solid", start_color=fond, end_color=fond),
        font=Font(color=police, bold=gras) if (police or gras) else None))
regle('$H2="Acceptée"', "C6EFCE", "006100", True)
regle('$H2="Refusée"', "EDEDED", "7F7F7F")
regle('$H2="Entretien"', "DDEBF7", "1F4E79")
ws.conditional_formatting.add(f"J2:J{N+1}", FormulaRule(formula=['$J2="Relancer"'],
    fill=PatternFill("solid", start_color="FCE4D6", end_color="FCE4D6"), font=Font(color="C65911", bold=True)))
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "1:1"

# ---------- Bilan ----------
b = wb.create_sheet("Bilan"); b.sheet_properties.tabColor = "2F6FD6"; b.sheet_view.showGridLines = False
b.column_dimensions["A"].width = 30; b.column_dimensions["B"].width = 14
b["A1"] = "Bilan des candidatures"; b["A1"].font = Font(size=16, bold=True, color=VERT)
b["A3"] = "Statut"; b["B3"] = "Nombre"
for c in ("A3", "B3"):
    b[c].font = Font(bold=True, color="FFFFFF"); b[c].fill = PatternFill("solid", start_color=VERT, end_color=VERT)
fin = Side(style="thin", color="D1D5DB")
for i, s in enumerate(STATUTS):
    r = 4 + i
    b.cell(row=r, column=1, value=s)
    b.cell(row=r, column=2, value=f'=COUNTIF({T}[Statut],A{r})')
r = 4 + len(STATUTS)
b.cell(row=r, column=1, value="Total").font = Font(bold=True)
b.cell(row=r, column=2, value=f"=SUM(B4:B{r-1})").font = Font(bold=True)
for rr in range(3, r + 1):
    for cc in (1, 2): b.cell(row=rr, column=cc).border = Border(bottom=fin)
b["A12"] = "Délai de relance (jours)"; b["B12"] = 10
b["B12"].fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC"); b["B12"].font = Font(bold=True)
b["C12"] = "← modifiable"; b["C12"].font = Font(italic=True, color=GRIS)
b["A13"] = "Candidatures envoyées"; b["B13"] = "=B5+B6+B7+B8+B9"
b["A14"] = "Réponses reçues"; b["B14"] = "=B7+B8+B9"
b["A15"] = "Taux de réponse"; b["B15"] = "=IFERROR(B14/B13,0)"; b["B15"].number_format = "0%"
b["A16"] = "À relancer aujourd'hui"; b["B16"] = f'=COUNTIF({T}[À faire],"Relancer")'
for c in ("B15", "B16"): b[c].font = Font(bold=True, color=VERT)
wb.defined_names["DelaiRelance"] = DefinedName("DelaiRelance", attr_text="Bilan!$B$12")

wb.active = 1
wb.properties.creator = "Clic par clic"; wb.properties.title = "Suivi des candidatures de stage"
wb.properties.language = "fr-FR"
wb.save(OUT)
print("écrit", OUT)
