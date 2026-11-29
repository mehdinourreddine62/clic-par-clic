"""Génère src/modeles/memoire.docx (modèle de mémoire vide, consignes en gris).
Lancer : python3 outils/modele_memoire.py  (python-docx requis). Même base que outils/modele_rapport.py.
Règles retenues (synthèse de guides universitaires : Toulouse 2, Nanterre, Lorraine, Angers, Lyon 2, BU) :
Times New Roman 12, interligne 1,5, texte justifié, marges 2,5 cm ; notes de bas de page en 10, interligne simple ;
citations longues détachées en retrait, 11, interligne simple ; légende des tableaux au-dessus, des figures au-dessous ;
ordre : page de titre, engagement de non-plagiat, remerciements, résumé et abstract, sommaire, sigles,
listes des figures et des tableaux, puis le corps (numéroté à partir de 1 dès l'introduction), bibliographie, annexes."""
import sys, copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/memoire.docx"
ACC = RGBColor(0x1F, 0x1F, 0x1F); GRIS = RGBColor(0x80, 0x80, 0x80)
FONT = "Times New Roman"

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
titre("Heading 1", 16, 0, 18, saut=True)
titre("Heading 2", 14, 18, 8)
titre("Heading 3", 12, 12, 6)
st["Heading 3"].font.color.rgb = RGBColor(0x26, 0x26, 0x26)

# titre de page sans numéro et hors sommaire (Remerciements, Sommaire…)
tp = st.add_style("Titre de page", WD_STYLE_TYPE.PARAGRAPH); tp.base_style = normal
tp.font.size = Pt(16); tp.font.bold = True; tp.font.color.rgb = ACC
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


# ---------- styles propres au mémoire ----------
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.parser import parse_xml
def style_para(nom, sid):
    try: return st[nom]
    except KeyError:
        s = st.add_style(nom, WD_STYLE_TYPE.PARAGRAPH); s.element.set(qn("w:styleId"), sid); s.base_style = normal; return s
fn = style_para("footnote text", "FootnoteText")
fn.font.size = Pt(10); fn.paragraph_format.line_spacing = 1.0; fn.paragraph_format.space_after = Pt(0)
fn.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
try: fr = st["footnote reference"]
except KeyError:
    fr = st.add_style("footnote reference", WD_STYLE_TYPE.CHARACTER); fr.element.set(qn("w:styleId"), "FootnoteReference")
fr.font.superscript = True
for s_ in (fn, fr):  # styles intégrés de Word : pas « personnalisés », sinon Word en crée un doublon
    if s_.element.get(qn("w:customStyle")) is not None: del s_.element.attrib[qn("w:customStyle")]
q = st["Quote"]; q.font.size = Pt(11); q.font.italic = False; q.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
qp = q.paragraph_format; qp.left_indent = qp.right_indent = Cm(1.5); qp.line_spacing = 1.0
qp.space_before = Pt(6); qp.space_after = Pt(12); qp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
for s in (st["Heading 1"], st["Heading 2"], st["Heading 3"]): s.font.color.rgb = ACC

# partie « notes de bas de page » (séparateurs + une note d'exemple)
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
foot_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes {W}>
<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>
<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:rPr><w:rStyle w:val="Consigne"/></w:rPr><w:t>Exemple de note : NOM, Prénom. Titre de l'ouvrage. Ville : Éditeur, année, p. 12. Supprimez cette note.</w:t></w:r></w:p></w:footnote>
</w:footnotes>"""
fpart = Part(PackURI("/word/footnotes.xml"), "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
             foot_xml.encode("utf-8"), doc.part.package)
doc.part.relate_to(fpart, RT.FOOTNOTES)
sett = doc.settings.element
fpr = parse_xml(f'<w:footnotePr {W}><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
sett.insert_element_before(fpr, "w:endnotePr", "w:compat", "w:docVars", "w:rsids", "m:mathPr", "w:attachedSchema",
    "w:themeFontLang", "w:clrSchemeMapping", "w:doNotIncludeSubdocsInStats", "w:doNotAutoCompressPictures",
    "w:forceUpgrade", "w:captions", "w:readModeInkLockDown", "w:smartTagType", "sl:schemaLibrary",
    "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator")
def note(p):
    r = p.add_run(); r.style = fr
    r._r.append(el("w:footnoteReference", **{"w:id": 1}))

def tableau_simple(lignes, entetes, largeurs):
    t = doc.add_table(rows=1 + len(lignes), cols=len(entetes)); t.style = st["Table Grid"]
    for j, e in enumerate(entetes):
        c = t.cell(0, j); c.text = ""; r = c.paragraphs[0].add_run(e); r.bold = True
    for i, l in enumerate(lignes, 1):
        for j, v in enumerate(l):
            c = t.cell(i, j); c.text = ""; consigne(c.paragraphs[0], v)
    for row in t.rows:
        for j, c in enumerate(row.cells):
            c.width = Cm(largeurs[j])
            for p in c.paragraphs: p.paragraph_format.line_spacing = 1.0; p.paragraph_format.space_after = Pt(2); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return t

c = WD_ALIGN_PARAGRAPH.CENTER
# ---------- page de titre ----------
for t in ("[UNIVERSITÉ]", "[UFR / Faculté] – [Département]"):
    p = para(align=c); p.paragraph_format.space_after = Pt(0); consigne(p, t)
para(aide="[Logo de l'université]", align=c)
for _ in range(2): para()
p = para(align=c); consigne(p, "Mémoire de [Master 1 / Master 2]").font.size = Pt(14)
p = para(align=c); consigne(p, "Mention [intitulé] – Parcours [intitulé]")
para()
p = para(align=c); r = consigne(p, "[TITRE DU MÉMOIRE]"); r.bold = True; r.font.size = Pt(20); r.italic = False
p = para(align=c); consigne(p, "[Sous-titre éventuel]").font.size = Pt(14)
for _ in range(2): para()
p = para(align=c); r = p.add_run("Présenté par "); consigne(p, "[Prénom NOM]")
p = para(align=c); r = p.add_run("Sous la direction de "); consigne(p, "[Prénom NOM, fonction]")
para()
p = para(align=c); p.paragraph_format.space_after = Pt(0); p.add_run("Soutenu le "); consigne(p, "[jj/mm/aaaa]")
p = para(align=c); p.add_run("Année universitaire "); consigne(p, "[2026-2027]")
para()
para(aide="Votre établissement impose souvent sa propre page de titre : si c'est le cas, remplacez celle-ci par la sienne.", align=WD_ALIGN_PARAGRAPH.LEFT)
saut_page()

# ---------- engagement de non-plagiat ----------
para("Engagement de non-plagiat", style="Titre de page")
p = para(); p.add_run("Je soussigné(e) "); consigne(p, "[Prénom NOM]")
p.add_run(", déclare être pleinement conscient(e) que le plagiat de documents ou d'une partie d'un document "
          "publiés sous toute forme de support, y compris internet, constitue une violation des droits d'auteur "
          "ainsi qu'une fraude caractérisée. En conséquence, je m'engage à citer toutes les sources que j'ai "
          "utilisées pour écrire ce mémoire.")
p = para(); p.add_run("Fait à "); consigne(p, "[ville]"); p.add_run(", le "); consigne(p, "[jj/mm/aaaa]"); p.add_run(".")
p = para(); p.add_run("Signature : ")
para(aide="Si votre université fournit son propre formulaire d'engagement, utilisez-le à la place de cette page.")
saut_page()

# ---------- remerciements ----------
para("Remerciements", style="Titre de page")
para(aide="Remerciez votre directeur ou directrice de mémoire, les personnes interrogées ou qui vous ont aidé, puis vos proches. Une page au plus.")
saut_page()

# ---------- résumé / abstract ----------
para("Résumé", style="Titre de page")
para(aide="En 150 à 250 mots : le sujet, la question de recherche, la méthode, les principaux résultats et la conclusion. Rédigez-le en dernier.")
p = para(); r = p.add_run("Mots-clés : "); r.bold = True; consigne(p, "[5 à 8 mots-clés, séparés par des virgules]")
para()
para("Abstract", style="Titre de page")
para(aide="Traduction du résumé en anglais, relue avec soin.")
p = para(); r = p.add_run("Keywords: "); r.bold = True; consigne(p, "[5 to 8 keywords]")
saut_page()

# ---------- sommaire ----------
para("Sommaire", style="Titre de page")
p = para(); champ(p, 'TOC \\o "1-3" \\h \\z \\u',
                  "Faites un clic droit ici puis « Mettre à jour les champs » : le sommaire se remplit avec vos titres et leurs numéros de page.")
saut_page()

# ---------- sigles ----------
para("Liste des sigles et abréviations", style="Titre de page")
para(aide="Classez les sigles par ordre alphabétique. Écrivez chaque sigle en entier la première fois qu'il apparaît dans le texte.")
tableau_simple([["[INSEE]", "[Institut national de la statistique et des études économiques]"], ["[Sigle]", "[Signification]"]],
               ["Sigle", "Signification"], [3.5, 12.5])
saut_page()

# ---------- listes des figures et des tableaux ----------
para("Liste des figures", style="Titre de page")
p = para(); champ(p, 'TOC \\h \\z \\c "Figure"', "Clic droit ici puis « Mettre à jour les champs ». Supprimez cette liste si le mémoire n'a pas de figure.")
para()
para("Liste des tableaux", style="Titre de page")
p = para(); champ(p, 'TOC \\h \\z \\c "Tableau"', "Clic droit ici puis « Mettre à jour les champs ». Supprimez cette liste si le mémoire n'a pas de tableau.")

# ---------- section 2 : numérotée à partir de 1 ----------
s2 = doc.add_section(WD_SECTION.NEW_PAGE)
s2.footer.is_linked_to_previous = False; s2.header.is_linked_to_previous = False
s2._sectPr.insert_element_before(el("w:pgNumType", **{"w:start": 1}), "w:cols", "w:formProt", "w:vAlign", "w:noEndnote",
    "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange")
fp = s2.footer.paragraphs[0]; fp.alignment = c; champ(fp, "PAGE", "1")
hp = s2.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r = hp.add_run("[Titre court du mémoire]"); r.style = cs; r.font.size = Pt(9)
s1.footer.is_linked_to_previous = False; s1.header.is_linked_to_previous = False

h(1, "Introduction", sans_numero=True)
p = para(aide="Amenez le sujet et montrez son intérêt, présentez l'état de la question, formulez la problématique (une question précise), "
              "vos hypothèses, la méthode suivie, puis annoncez le plan. Environ 10 % du mémoire.")
note(p)
para(aide="Exemple de citation courte dans le texte : comme l'écrit NOM, « citation de moins de trois lignes » (NOM, année, p. 12).")
p = doc.add_paragraph(style="Quote"); consigne(p, "Citation longue (plus de trois lignes) : elle se détache du texte, en retrait, en taille 11 et en interligne simple, sans guillemets. "
                                          "Elle est suivie de sa référence (NOM, année, p. 12). Style Citation dans Accueil › Styles.")

h(1, "Cadre théorique")
h(2, "Revue de la littérature", aide="Ce que disent les principaux auteurs sur votre sujet : regroupez-les par idées, pas par auteur.")
h(2, "Concepts clés", aide="Définissez les notions que vous utilisez, en citant vos sources.")
h(2, "Problématique et hypothèses", aide="Précisez la question de recherche et les hypothèses que la suite va tester.")

h(1, "Méthodologie")
h(2, "Terrain et population étudiée", aide="Où, quand, auprès de qui ; justifiez ces choix.")
h(2, "Outils de recueil des données", aide="Questionnaire, entretiens, observation, corpus : décrivez-les et placez les supports en annexe.")
h(3, "Présentation de l'échantillon")
p = doc.add_paragraph(style="Caption"); p.add_run("Tableau "); champ(p, "SEQ Tableau \\* ARABIC", "1"); p.add_run(" : Caractéristiques de l'échantillon")
tableau_simple([["[Critère]", "[Effectif]", "[%]"], ["[Critère]", "[Effectif]", "[%]"]], ["Critère", "Effectif", "Part"], [8, 4, 4])
p = para(); r = p.add_run("Source : "); r.font.size = Pt(10); consigne(p, "[enquête personnelle, année]").font.size = Pt(10)
para(aide="La légende d'un tableau se place au-dessus, celle d'une figure au-dessous ; la source juste en dessous. Références › Insérer une légende.")
h(3, "Méthode d'analyse", aide="Comment les données ont été traitées (logiciel, grille d'analyse).")

h(1, "Résultats")
h(2, "Premier résultat", aide="Présentez les faits observés, sans les interpréter encore. Un graphique vaut mieux qu'un long paragraphe.")
p = para(align=c); consigne(p, "[Graphique ou image ici]")
p = doc.add_paragraph(style="Caption"); p.add_run("Figure "); champ(p, "SEQ Figure \\* ARABIC", "1"); p.add_run(" : [Titre de la figure]")
h(2, "Deuxième résultat", aide="Même démarche.")

h(1, "Discussion")
h(2, "Validation des hypothèses", aide="Reprenez chaque hypothèse : est-elle confirmée, nuancée ou infirmée ?")
h(2, "Limites et perspectives", aide="Les limites de votre étude et les pistes pour la prolonger.")

h(1, "Conclusion", sans_numero=True,
  aide="Rappelez la problématique, répondez-y en résumant les résultats, puis ouvrez sur une question plus large. Pas d'idée nouvelle ni de citation.")

h(1, "Bibliographie", sans_numero=True,
  aide="Suivez la norme demandée par votre directeur ou directrice (APA 7 ou ISO 690 le plus souvent), la même pour toutes les références, "
       "classées par ordre alphabétique d'auteur. Ne citez que ce que vous avez lu. Zotero ou Références › Bibliographie les mettent en forme pour vous.")
para(aide="Ouvrage (APA 7) : Nom, P. (année). Titre de l'ouvrage en italique. Éditeur.")
para(aide="Article (APA 7) : Nom, P. (année). Titre de l'article. Nom de la revue, volume(numéro), pages. https://doi.org/…")
para(aide="Ouvrage (ISO 690) : NOM, Prénom. Titre de l'ouvrage. Ville : Éditeur, année.")
para(aide="Site web (ISO 690) : NOM DE L'ORGANISME. Titre de la page [en ligne]. Année. Disponible sur : adresse (consulté le jj/mm/aaaa).")

h(1, "Annexes", sans_numero=True,
  aide="Questionnaire, guide d'entretien, retranscriptions, données complètes. Numérotez-les, donnez-leur un titre et renvoyez-y dans le texte (voir annexe 1). "
       "Les annexes ne comptent généralement pas dans le nombre de pages demandé.")
h(2, "Annexe 1 : [titre]", sans_numero=True)

cp = doc.core_properties
cp.title = "Mémoire"; cp.author = ""; cp.last_modified_by = ""; cp.language = "fr-FR"
cp.comments = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/memoire-word/"
cp.keywords = "mémoire, master, modèle"
doc.save(OUT)
print("écrit", OUT)
