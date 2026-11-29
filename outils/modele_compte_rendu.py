"""Génère src/modeles/compte-rendu-de-reunion.docx (modèle vide, consignes en gris).
Lancer : python3 outils/modele_compte_rendu.py  (python-docx requis).
Structure retenue (guides de rédaction) : en-tête, objet, informations pratiques, participants (présents, excusés,
absents), ordre du jour, déroulement point par point (échanges puis décision), relevé des actions
(action, responsable, échéance, statut), prochaine réunion ; rédaction neutre, à la 3e personne, envoyée sous 48 h."""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/compte-rendu-de-reunion.docx"
ACC = RGBColor(0x2F, 0x4B, 0x7C); GRIS = RGBColor(0x80, 0x80, 0x80); FONT = "Calibri"
doc = Document(); st = doc.styles
def el(tag, **a):
    e = OxmlElement(tag)
    for k, v in a.items(): e.set(qn(k), str(v))
    return e
rpr = st.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
for t in ("w:rFonts", "w:lang"):
    for x in rpr.findall(qn(t)): rpr.remove(x)
rpr.insert(0, el("w:rFonts", **{"w:ascii": FONT, "w:hAnsi": FONT, "w:eastAsia": FONT, "w:cs": FONT}))
rpr.insert_element_before(el("w:lang", **{"w:val": "fr-FR", "w:eastAsia": "fr-FR", "w:bidi": "ar-SA"}), "w:eastAsianLayout", "w:specVanish", "w:oMath")
for s in st:
    r = s.element.find(qn("w:rPr"))
    if r is not None and s.name.startswith(("Heading", "Title")):
        f = r.find(qn("w:rFonts"))
        if f is not None: r.remove(f)
n = st["Normal"]; n.font.name = FONT; n.font.size = Pt(11)
n.paragraph_format.space_after = Pt(4); n.paragraph_format.line_spacing = 1.15
cs = st.add_style("Consigne", WD_STYLE_TYPE.CHARACTER); cs.font.italic = True; cs.font.color.rgb = GRIS
h = st["Heading 1"]; h.font.size = Pt(13); h.font.bold = True; h.font.color.rgb = ACC
h.paragraph_format.space_before = Pt(10); h.paragraph_format.space_after = Pt(6); h.paragraph_format.keep_with_next = True
h2 = st["Heading 2"]; h2.font.size = Pt(11.5); h2.font.bold = True; h2.font.color.rgb = RGBColor(0x1B, 0x24, 0x33)
h2.paragraph_format.space_before = Pt(6); h2.paragraph_format.space_after = Pt(3); h2.paragraph_format.keep_with_next = True

s = doc.sections[0]; s.page_height, s.page_width = Cm(29.7), Cm(21)
for m in ("left_margin", "right_margin"): setattr(s, m, Cm(2))
s.top_margin = s.bottom_margin = Cm(1.7); s.header_distance = s.footer_distance = Cm(0.9)

def p(texte=None, aide=None, gras=False, style=None, align=None, apres=None):
    q = doc.add_paragraph(style=style)
    if texte:
        r = q.add_run(texte); r.bold = gras
    if aide: q.add_run(aide).style = cs
    if align is not None: q.alignment = align
    if apres is not None: q.paragraph_format.space_after = Pt(apres)
    return q
def fond(cell, couleur):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(el("w:shd", **{"w:val": "clear", "w:color": "auto", "w:fill": couleur}))
def tableau(entetes, lignes, largeurs, entete_colonne=False):
    t = doc.add_table(rows=(1 if entetes else 0) + len(lignes), cols=len(largeurs)); t.style = st["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    i0 = 0
    if entetes:
        for j, e in enumerate(entetes):
            c = t.cell(0, j); c.text = ""; r = c.paragraphs[0].add_run(e); r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255); fond(c, "2F4B7C")
        i0 = 1
    for i, l in enumerate(lignes, i0):
        for j, v in enumerate(l):
            c = t.cell(i, j); c.text = ""
            if entete_colonne and j == 0:
                r = c.paragraphs[0].add_run(v); r.bold = True; fond(c, "E4EAF4")
            elif v: c.paragraphs[0].add_run(v).style = cs
    t.autofit = False
    for j, w in enumerate(largeurs): t.columns[j].width = Cm(w)
    grid = t._tbl.tblGrid
    for j, gc in enumerate(grid.findall(qn("w:gridCol"))): gc.set(qn("w:w"), str(int(largeurs[j] * 567)))
    for row in t.rows:
        trPr = row._tr.get_or_add_trPr(); trPr.append(el("w:cantSplit"))
        for j, c in enumerate(row.cells):
            c.width = Cm(largeurs[j])
            for q in c.paragraphs: q.paragraph_format.space_after = Pt(1); q.paragraph_format.keep_with_next = True
    return t
def champ(q, instr, txt):
    for typ in ("begin", None, "separate", txt, "end"):
        r = q.add_run()
        if typ == "begin" or typ == "separate" or typ == "end": r._r.append(el("w:fldChar", **{"w:fldCharType": typ}))
        elif typ is None:
            it = el("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {instr} "; r._r.append(it)
        else: r.text = typ
    return q

# en-tête de page : organisation à gauche
hp = s.header.paragraphs[0]; r = hp.add_run("[Nom de l'organisation – service]"); r.style = cs; r.font.size = Pt(9)
fp = s.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = fp.add_run("Compte rendu – page "); r.font.size = Pt(9); r.font.color.rgb = GRIS
champ(fp, "PAGE", "1"); r = fp.add_run(" sur "); r.font.size = Pt(9); r.font.color.rgb = GRIS; champ(fp, "NUMPAGES", "1")
for run in fp.runs: run.font.size = Pt(9)

# titre
q = p(align=WD_ALIGN_PARAGRAPH.CENTER, apres=2); r = q.add_run("COMPTE RENDU DE RÉUNION"); r.bold = True; r.font.size = Pt(18); r.font.color.rgb = ACC
q = p(align=WD_ALIGN_PARAGRAPH.CENTER, apres=12); q.add_run("Objet : ").bold = True; q.add_run("[sujet de la réunion, en quelques mots]").style = cs

tableau(None, [["Date et heure", "[jj/mm/aaaa, de hh h mm à hh h mm]"], ["Lieu", "[salle, adresse ou visioconférence]"],
               ["Animée par", "[Prénom NOM, fonction]"], ["Rédigé par", "[Prénom NOM]"], ["Diffusion", "[participants + autres destinataires]"]],
        [4, 13], entete_colonne=True)

doc.add_heading("Participants", level=1)
tableau(None, [["Présents", "[Prénom NOM (fonction), Prénom NOM (fonction)…]"], ["Excusés", "[Prénom NOM]"], ["Absents", "[Prénom NOM]"]],
        [4, 13], entete_colonne=True)

doc.add_heading("Ordre du jour", level=1)
for i in (1, 2, 3):
    q = p(f"{i}. "); q.add_run("[Point à l'ordre du jour]").style = cs; q.paragraph_format.left_indent = Cm(0.5)

doc.add_heading("Déroulement de la réunion", level=1)
p(aide="Reprenez chaque point dans l'ordre du jour : résumez les échanges sans tout retranscrire, à la 3e personne et sur un ton neutre (« Le service propose… », « Il est décidé… »), puis notez clairement la décision. Envoyez le compte rendu en PDF dans les 48 heures.", apres=6)
for i in (1, 2, 3):
    doc.add_heading(f"{i}. [Point à l'ordre du jour]", level=2)
    q = p("Échanges : ", gras=True); q.add_run("[positions exprimées et arguments principaux, au présent ou au passé composé, sans jugement]").style = cs
    q = p("Décision : ", gras=True); q.add_run("[ce qui est décidé ; « Point reporté » si aucune décision]").style = cs

doc.add_heading("Relevé des actions", level=1)
tableau(["N°", "Action à mener", "Responsable", "Échéance", "Statut"],
        [["1", "[verbe d'action + résultat attendu]", "[Prénom NOM]", "[jj/mm]", "[à faire]"],
         ["2", "", "", "", ""], ["3", "", "", "", ""]], [1, 7.5, 3.5, 2.5, 2.5])

doc.add_heading("Prochaine réunion", level=1)
q = p(aide="[jj/mm/aaaa à hh h mm, lieu] – points prévus : [suivi des actions, nouveaux sujets]")

cp = doc.core_properties
cp.title = "Compte rendu de réunion"; cp.author = ""; cp.last_modified_by = ""; cp.language = "fr-FR"
cp.comments = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/compte-rendu-de-reunion-word/"
doc.save(OUT); print("écrit", OUT)
