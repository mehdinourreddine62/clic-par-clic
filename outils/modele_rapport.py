"""Génère src/modeles/rapport-de-stage.docx (modèle vide avec consignes en gris).
Lancer : python3 outils/modele_rapport.py  (python-docx requis).
Structure : section 1 sans numéro (page de garde, remerciements, sommaire, table des figures),
section 2 numérotée à partir de 1 dès l'introduction ; titres I. 1) a) liés aux styles Titre 1 à 3."""
import sys, copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/rapport-de-stage.docx"
ACC = RGBColor(0x14, 0x5A, 0x3C); GRIS = RGBColor(0x80, 0x80, 0x80)
FONT = "Calibri"

doc = Document()
st = doc.styles

def el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items(): e.set(qn(k), str(v))
    return e

# ---------- valeurs par défaut : français, Calibri ----------
rpr = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
for t in ("w:rFonts", "w:lang"):
    for x in rpr.findall(qn(t)): rpr.remove(x)
rpr.insert(0, el("w:rFonts", **{"w:ascii": FONT, "w:hAnsi": FONT, "w:eastAsia": FONT, "w:cs": FONT}))
rpr.insert_element_before(el("w:lang", **{"w:val": "fr-FR", "w:eastAsia": "fr-FR", "w:bidi": "ar-SA"}),
                          "w:eastAsianLayout", "w:specVanish", "w:oMath")
for s in st:
    if s.type == WD_STYLE_TYPE.PARAGRAPH or s.type == WD_STYLE_TYPE.CHARACTER:
        r = s.element.find(qn("w:rPr"))
        if r is not None:
            f = r.find(qn("w:rFonts"))
            if f is not None and s.name.startswith(("Heading", "Title")): r.remove(f)

normal = st["Normal"]
normal.font.name = FONT; normal.font.size = Pt(12)
pf = normal.paragraph_format
pf.line_spacing = 1.5; pf.space_after = Pt(6); pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

def titre(nom, taille, avant, apres, saut=False, couleur=ACC):
    s = st[nom]; s.font.name = FONT; s.font.size = Pt(taille); s.font.bold = True
    s.font.color.rgb = couleur; s.font.italic = False
    p = s.paragraph_format; p.space_before = Pt(avant); p.space_after = Pt(apres)
    p.keep_with_next = True; p.page_break_before = saut; p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.line_spacing = 1.15
    return s
titre("Heading 1", 18, 0, 18, saut=True)
titre("Heading 2", 14, 18, 8)
titre("Heading 3", 12, 12, 6)
st["Heading 3"].font.color.rgb = RGBColor(0x26, 0x26, 0x26)

# titre de page sans numéro et hors sommaire (Remerciements, Sommaire…)
tp = st.add_style("Titre de page", WD_STYLE_TYPE.PARAGRAPH); tp.base_style = normal
tp.font.size = Pt(18); tp.font.bold = True; tp.font.color.rgb = ACC
tp.paragraph_format.space_after = Pt(18); tp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
tp.paragraph_format.keep_with_next = True
# consignes en gris, à supprimer
cs = st.add_style("Consigne", WD_STYLE_TYPE.CHARACTER)
cs.font.italic = True; cs.font.color.rgb = GRIS
# légende
cap = st["Caption"]; cap.font.size = Pt(10); cap.font.italic = True; cap.font.bold = False
cap.font.color.rgb = RGBColor(0x40, 0x40, 0x40); cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
# entrées du sommaire
for i in (1, 2, 3):
    try: s = st[f"TOC {i}"]
    except KeyError:
        s = st.add_style(f"TOC {i}", WD_STYLE_TYPE.PARAGRAPH); s.base_style = normal
    s.paragraph_format.space_after = Pt(4); s.paragraph_format.left_indent = Cm(0.6 * (i - 1))
    s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    s.font.bold = (i == 1)
    s.paragraph_format.line_spacing = 1.15

# ---------- numérotation I. 1) a) liée aux Titres 1 à 3 ----------
numbering = doc.part.numbering_part.element
absid, numid = 90, 90
an = el("w:abstractNum", **{"w:abstractNumId": absid})
an.append(el("w:multiLevelType", **{"w:val": "multilevel"}))
for lvl, (fmt, txt, style, ind) in enumerate([("upperRoman", "%1.", "Heading1", 0),
                                              ("decimal", "%2)", "Heading2", 0),
                                              ("lowerLetter", "%3)", "Heading3", 0)]):
    l = el("w:lvl", **{"w:ilvl": lvl})
    l.append(el("w:start", **{"w:val": 1})); l.append(el("w:numFmt", **{"w:val": fmt}))
    if lvl: l.append(el("w:lvlRestart", **{"w:val": lvl}))
    l.append(el("w:pStyle", **{"w:val": style}))
    l.append(el("w:suff", **{"w:val": "space"}))
    l.append(el("w:lvlText", **{"w:val": txt})); l.append(el("w:lvlJc", **{"w:val": "left"}))
    ppr = el("w:pPr"); ppr.append(el("w:ind", **{"w:left": 0, "w:firstLine": 0})); l.append(ppr)
    an.append(l)
for lvl in range(3, 9):  # Word attend 9 niveaux ; ceux-ci ne servent pas
    l = el("w:lvl", **{"w:ilvl": lvl})
    for e in (el("w:start", **{"w:val": 1}), el("w:numFmt", **{"w:val": "decimal"}), el("w:lvlText", **{"w:val": f"%{lvl+1}."}), el("w:lvlJc", **{"w:val": "left"})):
        l.append(e)
    an.append(l)
numbering.insert(0, an)
num = el("w:num", **{"w:numId": numid}); num.append(el("w:abstractNumId", **{"w:val": absid}))
numbering.append(num)
for lvl, nom in enumerate(("Heading 1", "Heading 2", "Heading 3")):
    ppr = st[nom].element.get_or_add_pPr()
    np_ = ppr.get_or_add_numPr()
    np_.get_or_add_ilvl().val = lvl; np_.get_or_add_numId().val = numid
    for x in ppr.findall(qn("w:outlineLvl")): ppr.remove(x)
    ppr.insert_element_before(el("w:outlineLvl", **{"w:val": lvl}), "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")

# ---------- aides ----------
def consigne(p, texte):
    r = p.add_run(texte); r.style = cs; return r
def para(texte=None, aide=None, style=None, align=None):
    p = doc.add_paragraph(style=style)
    if texte: p.add_run(texte)
    if aide: consigne(p, aide)
    if align is not None: p.alignment = align
    return p
def h(niveau, texte, aide=None, sans_numero=False):
    p = doc.add_heading(texte, level=niveau)
    if sans_numero:
        np_ = p._p.get_or_add_pPr().get_or_add_numPr()
        np_.get_or_add_ilvl().val = 0; np_.get_or_add_numId().val = 0
    if aide: para(aide=aide)
    return p
def champ(p, instr, texte_aide):
    """Champ Word (sommaire, n° de page, légende…) avec un texte affiché avant la mise à jour."""
    r = p.add_run(); r._r.append(el("w:fldChar", **{"w:fldCharType": "begin"}))
    r = p.add_run(); it = el("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = f" {instr} "; r._r.append(it)
    r = p.add_run(); r._r.append(el("w:fldChar", **{"w:fldCharType": "separate"}))
    r = p.add_run(texte_aide)
    if texte_aide and not texte_aide.isdigit(): r.style = cs
    r = p.add_run(); r._r.append(el("w:fldChar", **{"w:fldCharType": "end"}))
def saut_page():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

# ---------- mise en page ----------
s1 = doc.sections[0]
s1.page_height, s1.page_width = Cm(29.7), Cm(21)
for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"): setattr(s1, m, Cm(2.5))
s1.header_distance = s1.footer_distance = Cm(1.25)

# ---------- page de garde ----------
c = WD_ALIGN_PARAGRAPH.CENTER
para(aide="[Logo de l'établissement]", align=WD_ALIGN_PARAGRAPH.LEFT)
para(aide="[Nom de l'établissement] – [Nom de la formation]", align=WD_ALIGN_PARAGRAPH.LEFT)
for _ in range(3): para()
p = para(align=c); r = p.add_run("RAPPORT DE STAGE"); r.bold = True; r.font.size = Pt(28); r.font.color.rgb = ACC
p = para(align=c); consigne(p, "[Intitulé du stage ou de la mission principale]").font.size = Pt(16)
for _ in range(2): para()
p = para(align=c); consigne(p, "[Nom de l'entreprise d'accueil] – [Ville]")
p = para(align=c); consigne(p, "Du [jj/mm/aaaa] au [jj/mm/aaaa]")
for _ in range(3): para()
for lab, val in (("Présenté par : ", "[Prénom NOM]"), ("Tuteur en entreprise : ", "[Prénom NOM, fonction]"),
                 ("Enseignant référent : ", "[Prénom NOM]"), ("Année universitaire : ", "[2026-2027]")):
    p = para(align=WD_ALIGN_PARAGRAPH.LEFT); p.paragraph_format.space_after = Pt(0)
    r = p.add_run(lab); r.bold = True; consigne(p, val)
para(); para(aide="Remplacez les textes gris entre crochets par vos informations. Supprimez chaque consigne grise une fois la partie rédigée.",
             align=WD_ALIGN_PARAGRAPH.LEFT)
saut_page()

# ---------- remerciements ----------
para("Remerciements", style="Titre de page")
para(aide="Remerciez en quelques lignes votre tuteur en entreprise, l'équipe qui vous a accueilli et votre enseignant référent. "
          "Restez sobre : une demi-page suffit.")
saut_page()

# ---------- sommaire ----------
para("Sommaire", style="Titre de page")
p = para(); champ(p, 'TOC \\o "1-3" \\h \\z \\u',
                  "Faites un clic droit ici puis « Mettre à jour les champs » : le sommaire se remplit avec vos titres et leurs numéros de page.")
saut_page()
para("Table des figures", style="Titre de page")
p = para(); champ(p, 'TOC \\h \\z \\c "Figure"',
                  "Faites un clic droit ici puis « Mettre à jour les champs » : la liste de vos figures légendées apparaît. Supprimez cette page si votre rapport n'a pas de figure.")

# ---------- section 2 : numérotée à partir de 1 ----------
s2 = doc.add_section(WD_SECTION.NEW_PAGE)
s2.footer.is_linked_to_previous = False; s2.header.is_linked_to_previous = False
s2._sectPr.insert_element_before(el("w:pgNumType", **{"w:start": 1}), "w:cols", "w:formProt", "w:vAlign", "w:noEndnote",
    "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange")
fp = s2.footer.paragraphs[0]; fp.alignment = c
champ(fp, "PAGE", "1")
hp = s2.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = hp.add_run("Rapport de stage – "); r.font.size = Pt(9); r.font.color.rgb = GRIS
r = hp.add_run("[Prénom NOM] – [Entreprise]"); r.style = cs; r.font.size = Pt(9)
# en-tête et pied vides pour la section 1
s1.footer.is_linked_to_previous = False; s1.header.is_linked_to_previous = False

h(1, "Introduction", sans_numero=True,
  aide="Présentez en une page : l'entreprise en une phrase, la période et le service du stage, votre mission principale, "
       "la question à laquelle votre rapport répond (problématique), puis annoncez le plan en trois parties.")

h(1, "Présentation de l'entreprise")
h(2, "Historique et activité", aide="Date de création, secteur, produits ou services, chiffres clés (effectif, chiffre d'affaires). Citez vos sources.")
h(2, "Organisation et service d'accueil")
h(3, "L'organigramme", aide="Insérez l'organigramme (Insertion › SmartArt › Hiérarchie, ou une image), puis sa légende avec Références › Insérer une légende.")
p = para(align=c); consigne(p, "[Image ou organigramme ici]")
p = doc.add_paragraph(style="Caption"); p.add_run("Figure "); champ(p, "SEQ Figure \\* ARABIC", "1"); p.add_run(" : Organigramme de l'entreprise")
h(3, "Le service d'accueil", aide="Rôle du service, nombre de personnes, place de votre tuteur.")
h(2, "Marché et concurrents", aide="Clients, principaux concurrents, ce qui distingue l'entreprise.")

h(1, "Missions réalisées")
h(2, "Mission principale", aide="Objectif, étapes, outils utilisés, résultat obtenu (chiffré si possible).")
h(2, "Missions secondaires", aide="Deux ou trois missions plus courtes, avec ce que chacune vous a appris.")
h(2, "Outils et méthodes", aide="Logiciels, méthodes de travail, réunions. Un tableau peut résumer : outil, usage, niveau atteint.")

h(1, "Analyse et bilan")
h(2, "Difficultés rencontrées et solutions", aide="Une difficulté concrète, ce que vous avez essayé, ce qui a fonctionné.")
h(2, "Compétences acquises", aide="Compétences techniques et relationnelles, avec un exemple pour chacune.")
h(2, "Apports pour le projet professionnel", aide="Ce que ce stage confirme ou change dans votre projet.")

h(1, "Conclusion", sans_numero=True,
  aide="Répondez à la problématique de l'introduction, résumez l'essentiel du stage, puis ouvrez sur la suite de votre parcours.")

h(1, "Bibliographie", sans_numero=True,
  aide="Classez les sources par ordre alphabétique d'auteur. Pour qu'elles se mettent en forme seules : Références › Insérer une citation, puis Bibliographie.")
para(aide="Livre : NOM, Prénom. Titre du livre. Ville : Éditeur, année.")
para(aide="Site web : NOM DE L'ORGANISME. Titre de la page [en ligne]. Disponible sur : adresse du site (consulté le jj/mm/aaaa).")

h(1, "Annexes", sans_numero=True,
  aide="Documents utiles mais trop longs pour le corps du rapport : fiche de poste, questionnaire, captures d'écran. Numérotez-les et citez-les dans le texte (voir annexe 1).")
p = h(2, "Annexe 1 : [titre]", sans_numero=True)

# ---------- propriétés ----------
cp = doc.core_properties
cp.title = "Rapport de stage"; cp.author = ""; cp.last_modified_by = ""; cp.language = "fr-FR"
cp.comments = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/rapport-de-stage-word/"
cp.keywords = "rapport de stage, modèle"
doc.save(OUT)
print("écrit", OUT)
