"""Génère src/modeles/soutenance-de-stage.pptx (modèle vide, consignes en gris, conseils dans les notes).
Lancer : python3 outils/modele_soutenance.py  (python-pptx requis).
Format 16:9 ; masque réglé (couleurs, police, bandeau) ; pied de page et numéro sur chaque diapositive
(espaces réservés du masque, donc modifiables par Insertion › En-tête/pied de page)."""
import sys, copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.oxml.ns import qn
from lxml import etree

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/soutenance-de-stage.pptx"
ACC = RGBColor(0x14, 0x5A, 0x3C); ACC2 = RGBColor(0x2F, 0x8F, 0x83); GRIS = RGBColor(0x80, 0x80, 0x80)
FOND = RGBColor(0xEE, 0xF5, 0xF1); NOIR = RGBColor(0x1F, 0x2A, 0x24)
FONT = "Calibri"

prs = Presentation()
# ---------- passage en 16:9 : on étire masque et dispositions ----------
k = 13.333 / 10
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
for lay in [prs.slide_master, *prs.slide_layouts]:
    for sh in lay.shapes:
        xf = sh._element.find(".//" + qn("a:xfrm"))
        if xf is not None and xf.find(qn("a:off")) is not None:  # seulement les formes qui ont leur propre position
            sh.left = int(sh.left * k); sh.width = int(sh.width * k)

# ---------- thème : couleurs et polices ----------
master = prs.slide_master
theme_part = [r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme")][0]
th = etree.fromstring(theme_part.blob)
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
couleurs = {"dk2": "1F2A24", "lt2": "EEF5F1", "accent1": "145A3C", "accent2": "2F8F83", "accent3": "E0A526",
            "accent4": "C0504D", "accent5": "4F81BD", "accent6": "8064A2"}
for nom, val in couleurs.items():
    e = th.find(f".//{A}clrScheme/{A}{nom}")
    for c in list(e): e.remove(c)
    etree.SubElement(e, f"{A}srgbClr", val=val)
for fnt in ("majorFont", "minorFont"):
    th.find(f".//{A}{fnt}/{A}latin").set("typeface", FONT)
th.find(f".//{A}clrScheme").set("name", "Clic par clic")
theme_part._blob = etree.tostring(th, xml_declaration=True, encoding="UTF-8", standalone=True)

# ---------- masque : bandeau vert à gauche, titres verts ----------
H = prs.slide_height
bar_xml = f"""<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<p:nvSpPr><p:cNvPr id="900" name="Bandeau"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{Inches(0.18)}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="fr-FR"/></a:p></p:txBody></p:sp>"""
tree = master.shapes._spTree
tree.insert(2, etree.fromstring(bar_xml))  # après nvGrpSpPr et grpSpPr : derrière le reste
tstyle = master.element.find(qn("p:txStyles")).find(qn("p:titleStyle")).find(qn("a:lvl1pPr"))
tstyle.set("algn", "l")
dr = tstyle.find(qn("a:defRPr")); dr.set("b", "1"); dr.set("sz", "3600")
sf = dr.find(qn("a:solidFill"))
if sf is not None: dr.remove(sf)
sf = etree.SubElement(dr, qn("a:solidFill")); etree.SubElement(sf, qn("a:schemeClr"), val="accent1")
dr.insert(0, sf)
for ph in master.placeholders:
    if ph.placeholder_format.type == PP_PLACEHOLDER.TITLE:
        ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(0.35), Inches(12), Inches(1.0)
        ph.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    elif ph.placeholder_format.type == PP_PLACEHOLDER.BODY:
        ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(1.6), Inches(12), Inches(5.0)
body = master.element.find(qn("p:txStyles")).find(qn("p:bodyStyle"))
for i, taille in enumerate(("2400", "2000", "1800", "1600", "1600"), 1):
    l = body.find(qn(f"a:lvl{i}pPr"))
    if l is not None: l.find(qn("a:defRPr")).set("sz", taille)

LAY_TITRE, LAY_CONTENU, LAY_TITRE_SEUL, LAY_VIDE = (prs.slide_layouts[i] for i in (0, 1, 5, 6))

# ---------- aides ----------
def gris(run, italique=True):
    run.font.color.rgb = GRIS; run.font.italic = italique
def para(tf, texte, aide=False, taille=None, gras=False, couleur=None, niveau=0, premier=False, align=PP_ALIGN.LEFT):
    p = tf.paragraphs[0] if premier else tf.add_paragraph()
    p.level = niveau
    r = p.add_run(); r.text = texte
    if aide: gris(r)
    if taille: r.font.size = Pt(taille)
    if gras: r.font.bold = True
    if couleur is not None: r.font.color.rgb = couleur
    if align is not None: p.alignment = align
    return p
def boite(slide, x, y, w, h, fond=FOND, ligne=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    s.adjustments[0] = 0.08
    s.fill.solid(); s.fill.fore_color.rgb = fond
    if ligne: s.line.color.rgb = ligne
    else: s.line.fill.background()
    s.shadow.inherit = False
    tf = s.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.TOP
    for m in ("margin_left", "margin_right"): setattr(tf, m, Inches(0.2))
    tf.margin_top = Inches(0.15)
    return s, tf
def pied(slide):
    """Copie les espaces réservés pied de page et numéro de la disposition dans la diapositive."""
    for ph in slide.slide_layout.placeholders:
        t = ph.placeholder_format.type
        if t in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
            el = copy.deepcopy(ph._element)
            slide.shapes._spTree.append(el)
    for sh in slide.placeholders:
        if sh.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
            tf = sh.text_frame; tf.clear(); r = tf.paragraphs[0].add_run(); r.text = "[Prénom NOM] – Soutenance de stage"
            r.font.size = Pt(11); r.font.color.rgb = GRIS
def notes(slide, texte):
    slide.notes_slide.notes_text_frame.text = texte
def titre(slide, texte):
    slide.shapes.title.text = texte

# ---------- 1. titre ----------
s = prs.slides.add_slide(LAY_TITRE)
s.shapes.title.text = "Soutenance de stage"
s.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb = ACC; s.shapes.title.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
st = s.placeholders[1].text_frame; st.clear()
para(st, "[Intitulé de la mission ou du stage]", aide=True, taille=22, premier=True, align=None)
para(st, "[Prénom NOM] – [Formation, établissement]", aide=True, taille=18, align=None)
para(st, "[Entreprise d'accueil] – [Date de la soutenance]", aide=True, taille=18, align=None)
notes(s, "Présentez-vous en une phrase, puis annoncez le sujet. Regardez le jury, pas l'écran. "
         "Comptez 20 secondes pour cette diapositive. Remplacez les textes gris par les vôtres sur chaque diapositive.")

# ---------- 2. plan ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Plan"); pied(s)
parties = ["L'entreprise", "Mes missions", "Les résultats", "Difficultés et solutions", "Bilan et projet"]
for i, t in enumerate(parties):
    y = Inches(1.75 + i * 1.0)
    rond = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.9), y, Inches(0.7), Inches(0.7))
    rond.fill.solid(); rond.fill.fore_color.rgb = ACC; rond.line.fill.background(); rond.shadow.inherit = False
    rt = rond.text_frame; rt.paragraphs[0].alignment = PP_ALIGN.CENTER; r = rt.paragraphs[0].add_run(); r.text = str(i + 1)
    r.font.bold = True; r.font.size = Pt(20); r.font.color.rgb = RGBColor(255, 255, 255)
    tb = s.shapes.add_textbox(Inches(1.85), y + Inches(0.08), Inches(9), Inches(0.6)).text_frame; tb.word_wrap = True
    para(tb, t, taille=24, premier=True, couleur=NOIR)
notes(s, "Lisez le plan rapidement (15 secondes) : il sert de repère au jury. Adaptez les parties à votre stage.")

# ---------- 3. entreprise ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "L'entreprise"); pied(s)
for i, (lab, aide) in enumerate((("Création", "[Année, ville]"), ("Effectif", "[Nombre de salariés]"), ("Activité", "[Secteur, produits]"))):
    b, tf = boite(s, Inches(0.8 + i * 4.05), Inches(1.8), Inches(3.75), Inches(1.9))
    para(tf, lab, gras=True, taille=16, couleur=ACC, premier=True)
    para(tf, aide, aide=True, taille=22)
b, tf = boite(s, Inches(0.8), Inches(4.05), Inches(7.8), Inches(2.6), fond=RGBColor(255, 255, 255), ligne=RGBColor(0xD1, 0xD5, 0xDB))
para(tf, "Ce qui la distingue", gras=True, taille=16, couleur=ACC, premier=True)
para(tf, "[Clients, concurrents, point fort en une phrase]", aide=True, taille=18)
b, tf = boite(s, Inches(8.9), Inches(4.05), Inches(3.75), Inches(2.6), fond=RGBColor(0xF5, 0xF5, 0xF5))
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
para(tf, "[Logo de l'entreprise]", aide=True, taille=16, premier=True, align=PP_ALIGN.CENTER)
notes(s, "Trois chiffres suffisent. Le jury ne retient pas une longue histoire de l'entreprise : une minute au plus. "
         "Pour le logo : Insertion › Images, puis supprimez le cadre gris.")

# ---------- 4. service ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Mon service et ma place"); pied(s)
noms = [("[Direction]", 5.15, 1.8), ("[Service A]", 1.6, 3.6), ("[Mon service]", 5.15, 3.6), ("[Service C]", 8.7, 3.6), ("[Moi : stagiaire]", 5.15, 5.3)]
for t, x, y in noms:
    moi = "Moi" in t or "Mon" in t
    b, tf = boite(s, Inches(x), Inches(y), Inches(3.0), Inches(1.0), fond=ACC if moi else FOND)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = para(tf, t, premier=True, taille=16, align=PP_ALIGN.CENTER, gras=moi, couleur=RGBColor(255, 255, 255) if moi else GRIS)
for x1, y1, x2, y2 in ((6.65, 2.8, 3.1, 3.6), (6.65, 2.8, 6.65, 3.6), (6.65, 2.8, 10.2, 3.6), (6.65, 4.6, 6.65, 5.3)):
    c = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); c.line.color.rgb = RGBColor(0x9C, 0xA3, 0xAF)
notes(s, "Montrez où vous étiez dans l'organisation et avec qui vous travailliez. "
         "Pour un vrai organigramme : Insertion › SmartArt › Hiérarchie.")

# ---------- 5. mission principale ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Ma mission principale"); pied(s)
for i, (lab, aide) in enumerate((("Objectif", "[Ce qu'on vous a demandé]"), ("Étapes", "[3 étapes au plus]"), ("Résultat", "[Ce qui a été produit, chiffré]"))):
    b, tf = boite(s, Inches(0.8 + i * 4.05), Inches(1.8), Inches(3.75), Inches(4.6))
    para(tf, f"{i+1}. {lab}", gras=True, taille=20, couleur=ACC, premier=True)
    para(tf, aide, aide=True, taille=18)
notes(s, "C'est le cœur de la soutenance : 3 à 4 minutes. Racontez dans l'ordre : objectif, ce que vous avez fait, résultat. "
         "Une diapositive peu chargée vous oblige à parler au lieu de lire.")

# ---------- 6. missions secondaires ----------
s = prs.slides.add_slide(LAY_CONTENU); titre(s, "Missions secondaires"); pied(s)
tf = s.placeholders[1].text_frame; tf.clear()
para(tf, "[Mission 2 : ce que vous avez fait, en une ligne]", aide=True, premier=True)
para(tf, "[Mission 3]", aide=True)
para(tf, "[Mission 4]", aide=True)
notes(s, "Une phrase par mission, avec ce qu'elle vous a appris. Pas plus de 4 puces.")

# ---------- 7. résultats : graphique ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Les résultats"); pied(s)
cd = CategoryChartData(); cd.categories = ["[Mois 1]", "[Mois 2]", "[Mois 3]", "[Mois 4]"]
cd.add_series("[Indicateur]", (10, 20, 30, 40))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.7), Inches(7.6), Inches(4.9), cd)
ch = gf.chart; ch.has_legend = False; ch.font.size = Pt(14)
ch.plots[0].series[0].format.fill.solid(); ch.plots[0].series[0].format.fill.fore_color.rgb = ACC
ch.plots[0].has_data_labels = True; ch.plots[0].data_labels.font.size = Pt(14)
ch.value_axis.has_major_gridlines = False; ch.value_axis.visible = False
b, tf = boite(s, Inches(8.8), Inches(1.7), Inches(3.85), Inches(4.9))
para(tf, "À retenir", gras=True, taille=18, couleur=ACC, premier=True)
para(tf, "[Le chiffre clé et ce qu'il montre]", aide=True, taille=18)
para(tf, "Pour vos chiffres : clic droit sur le graphique › Modifier les données.", aide=True, taille=14)
notes(s, "Un seul graphique, avec un message clair à droite. Dites ce que montre le graphique avant de le commenter. "
         "Pour mettre vos chiffres : clic droit sur le graphique, puis Modifier les données.")

# ---------- 8. difficultés ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Difficultés et solutions"); pied(s)
tab = s.shapes.add_table(4, 2, Inches(0.8), Inches(1.8), Inches(11.85), Inches(3.6)).table
tab.columns[0].width = Inches(5.9); tab.columns[1].width = Inches(5.95)
for c, t in enumerate(("Difficulté", "Solution trouvée")):
    cell = tab.cell(0, c); cell.text = t
    r = cell.text_frame.paragraphs[0].runs[0]; r.font.bold = True; r.font.size = Pt(18); r.font.color.rgb = RGBColor(255, 255, 255)
    cell.fill.solid(); cell.fill.fore_color.rgb = ACC
for l in range(1, 4):
    for c, t in enumerate((f"[Difficulté {l}]", f"[Ce que vous avez fait]")):
        cell = tab.cell(l, c); cell.text = t
        r = cell.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(16); gris(r)
        cell.fill.solid(); cell.fill.fore_color.rgb = FOND if l % 2 else RGBColor(255, 255, 255)
notes(s, "Le jury apprécie une difficulté honnête, à condition de montrer comment vous l'avez surmontée. "
         "Une ou deux lignes suffisent : supprimez les lignes vides du tableau.")

# ---------- 9. bilan ----------
s = prs.slides.add_slide(LAY_TITRE_SEUL); titre(s, "Bilan et projet professionnel"); pied(s)
for i, (lab, aide) in enumerate((("Compétences acquises", "[Techniques et relationnelles, avec un exemple]"),
                                 ("Ce que le stage m'a apporté", "[Ce qu'il confirme ou change dans votre projet]"))):
    b, tf = boite(s, Inches(0.8 + i * 6.05), Inches(1.8), Inches(5.8), Inches(4.6))
    para(tf, lab, gras=True, taille=20, couleur=ACC, premier=True)
    para(tf, aide, aide=True, taille=18)
notes(s, "Terminez sur une note positive et tournée vers la suite : votre projet, la poursuite d'études, l'emploi visé.")

# ---------- 10. merci ----------
s = prs.slides.add_slide(LAY_TITRE)
s.shapes.title.text = "Merci de votre attention"
s.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb = ACC; s.shapes.title.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
st = s.placeholders[1].text_frame; st.clear()
para(st, "Avez-vous des questions ?", taille=24, premier=True, couleur=NOIR, align=None)
notes(s, "Laissez cette diapositive affichée pendant les questions. Préparez à l'avance 3 questions probables "
         "et votre réponse. Vous pouvez garder des diapositives de secours après celle-ci.")

prs.core_properties.title = "Soutenance de stage"; prs.core_properties.author = ""
prs.core_properties.last_modified_by = ""; prs.core_properties.language = "fr-FR"
prs.core_properties.comments = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/soutenance-de-stage-powerpoint/"
prs.save(OUT)
print("écrit", OUT)
