"""Génère src/modeles/lettre-de-motivation-stage.docx (modèle vide, consignes en gris, tient sur une page).
Lancer : python3 outils/modele_lettre.py  (python-docx requis).
Règles retenues (Onisep, L'Étudiant, guides universitaires) : une page, Calibri 11, justifié, marges 2,5 cm,
expéditeur en haut à gauche, destinataire décalé à droite, lieu et date, objet, formule d'appel,
paragraphes vous / moi / nous / conclusion, formule de politesse, signature, pièce jointe ; envoi en PDF."""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = sys.argv[1] if len(sys.argv) > 1 else "src/modeles/lettre-de-motivation-stage.docx"
GRIS = RGBColor(0x80, 0x80, 0x80); FONT = "Calibri"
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
n = st["Normal"]; n.font.name = FONT; n.font.size = Pt(11)
pf = n.paragraph_format; pf.space_after = Pt(0); pf.line_spacing = 1.15; pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
cs = st.add_style("Consigne", WD_STYLE_TYPE.CHARACTER); cs.font.italic = True; cs.font.color.rgb = GRIS
corps = st.add_style("Corps de lettre", WD_STYLE_TYPE.PARAGRAPH); corps.base_style = n
corps.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; corps.paragraph_format.space_after = Pt(10)

s = doc.sections[0]; s.page_height, s.page_width = Cm(29.7), Cm(21)
for m in ("left_margin", "right_margin"): setattr(s, m, Cm(2.5))
s.top_margin = Cm(2); s.bottom_margin = Cm(2)

def p(texte=None, aide=None, style=None, retrait=None, align=None, apres=None, gras=False):
    q = doc.add_paragraph(style=style)
    if texte:
        r = q.add_run(texte); r.bold = gras
    if aide:
        r = q.add_run(aide); r.style = cs
    if retrait is not None: q.paragraph_format.left_indent = Cm(retrait)
    if align is not None: q.alignment = align
    if apres is not None: q.paragraph_format.space_after = Pt(apres)
    return q

# expéditeur
p(aide="[Prénom NOM]")
p(aide="[Adresse]")
p(aide="[Code postal, Ville]")
p(aide="[06 00 00 00 00]")
p(aide="[prenom.nom@mail.com]", apres=14)
# destinataire
D = 8.5
p(aide="[Nom de l'entreprise]", retrait=D)
p(aide="[Madame ou Monsieur Prénom NOM, fonction]", retrait=D)
p(aide="[Adresse]", retrait=D)
p(aide="[Code postal, Ville]", retrait=D, apres=14)
p(aide="[Ville], le [jj mois aaaa]", retrait=D, apres=18)
# objet
q = p("Objet : ", gras=True); r = q.add_run("Candidature pour un stage de "); r.bold = True
r = q.add_run("[durée] en [domaine], du [date] au [date]"); r.style = cs
q = p("Référence : ", aide="[référence de l'offre, si elle existe ; sinon supprimez cette ligne]", apres=18)
# appel
p("Madame, Monsieur,", apres=10)
q = doc.add_paragraph(style="Corps de lettre"); q.runs  # placeholders
q.add_run("[Vous] ").style = cs
q.add_run("Commencez par l'entreprise : ce que vous en savez et pourquoi elle vous attire (un projet, un produit, une valeur). "
          "Évitez « Je me permets de vous écrire » : entrez directement dans le sujet.").style = cs
q = doc.add_paragraph(style="Corps de lettre")
q.add_run("[Moi] ").style = cs
q.add_run("Présentez votre formation, puis deux ou trois compétences prouvées par un exemple concret "
          "(un projet de cours, un job, une association). Ne recopiez pas votre CV.").style = cs
q = doc.add_paragraph(style="Corps de lettre")
q.add_run("[Nous] ").style = cs
q.add_run("Montrez ce que vous apporteriez pendant le stage et ce que vous souhaitez y apprendre, "
          "en lien avec la mission proposée.").style = cs
q = doc.add_paragraph(style="Corps de lettre")
q.add_run("[Conclusion] ").style = cs
q.add_run("Proposez un entretien et précisez vos disponibilités (dates du stage, convention fournie par votre établissement).").style = cs
q = doc.add_paragraph(style="Corps de lettre")
q.add_run("Je vous prie d'agréer, Madame, Monsieur, l'expression de mes salutations distinguées.")
q.paragraph_format.space_after = Pt(22)
p(aide="[Prénom NOM]", retrait=D)
p(aide="[Signature]", retrait=D, apres=20)
p("Pièce jointe : curriculum vitae")
q = p(aide="Une page au maximum. Relisez-vous, supprimez toutes les consignes grises, puis enregistrez en PDF "
           "(Fichier › Exporter) sous le nom « Lettre de motivation NOM Prénom ».")
q.paragraph_format.space_before = Pt(14); q.runs[0].font.size = Pt(9)

cp = doc.core_properties
cp.title = "Lettre de motivation"; cp.author = ""; cp.last_modified_by = ""; cp.language = "fr-FR"
cp.comments = "Modèle gratuit Clic par clic : https://mehdinourreddine62.github.io/clic-par-clic/modeles/lettre-de-motivation-stage-word/"
doc.save(OUT); print("écrit", OUT)
