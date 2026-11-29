"""Images d'aperçu des modèles (src/modeles/images/*.webp).
Word : rendu du .docx par LibreOffice (pages choisies). Excel : feuille dessinée en HTML avec un exemple
rempli, capturée par Playwright (LibreOffice n'affiche pas les styles de tableau d'Excel).
Lancer : python3 outils/apercus_modeles.py  (soffice, pdftoppm, Pillow, node + playwright)."""
import subprocess, tempfile, os, glob, shutil, json
from PIL import Image

OUT = "src/modeles/images"; os.makedirs(OUT, exist_ok=True)
tmp = tempfile.mkdtemp()

def webp(png, nom, largeur=900):
    im = Image.open(png).convert("RGB")
    if im.width > largeur: im = im.resize((largeur, round(im.height * largeur / im.width)), Image.LANCZOS)
    im.save(f"{OUT}/{nom}", "WEBP", quality=82, method=6)

# ---------- Word ----------
shutil.copy("src/modeles/rapport-de-stage.docx", f"{tmp}/r.docx")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, f"{tmp}/r.docx"], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "110", "-png", f"{tmp}/r.pdf", f"{tmp}/p"], check=True)
pages = sorted(glob.glob(f"{tmp}/p-*.png"))
for i, n in ((1, "rapport-1.webp"), (8, "rapport-8.webp"), (9, "rapport-9.webp")):
    webp(pages[i - 1], n, 640)

shutil.copy("src/modeles/memoire.docx", f"{tmp}/m.docx")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, f"{tmp}/m.docx"], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "110", "-png", f"{tmp}/m.pdf", f"{tmp}/mm"], check=True)
mp = sorted(glob.glob(f"{tmp}/mm-*.png"))
for i in (1, 4, 8, 10):
    webp(mp[i - 1], f"memoire-{i}.webp", 640)

shutil.copy("src/modeles/lettre-de-motivation-stage.docx", f"{tmp}/l.docx")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, f"{tmp}/l.docx"], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "110", "-png", f"{tmp}/l.pdf", f"{tmp}/ll"], check=True)
lp = sorted(glob.glob(f"{tmp}/ll-*.png")); assert len(lp) == 1, "la lettre doit tenir sur une page"
webp(lp[0], "lettre-1.webp", 640)

shutil.copy("src/modeles/compte-rendu-de-reunion.docx", f"{tmp}/c.docx")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, f"{tmp}/c.docx"], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "110", "-png", f"{tmp}/c.pdf", f"{tmp}/cc"], check=True)
webp(sorted(glob.glob(f"{tmp}/cc-*.png"))[0], "compte-rendu-1.webp", 640)

# ---------- PowerPoint ----------
shutil.copy("src/modeles/soutenance-de-stage.pptx", f"{tmp}/s.pptx")
subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", tmp, f"{tmp}/s.pptx"], check=True, capture_output=True)
subprocess.run(["pdftoppm", "-r", "60", "-png", f"{tmp}/s.pdf", f"{tmp}/s"], check=True)
diapos = sorted(glob.glob(f"{tmp}/s-*.png"))
for i in (1, 2, 5, 7):
    webp(diapos[i - 1], f"soutenance-{i}.webp", 640)

# ---------- Excel : exemple rempli (fictif) ----------
lignes = [
    ("Lumen", "Assistante communication", "Lille", "24/11/2026", "04/12/2026", "Envoyée", "", ""),
    ("Atelier Brun", "Chargée de communication", "Lyon", "18/11/2026", "28/11/2026", "Envoyée", "", "Relancer"),
    ("Nova Médias", "Community manager", "Paris", "05/11/2026", "15/11/2026", "Entretien", "03/12/2026", "Préparer l'entretien"),
    ("Kiwi Studio", "Stagiaire marketing", "Lens", "", "", "À envoyer", "", "Envoyer"),
    ("Orbe Conseil", "Assistante événementiel", "Arras", "28/10/2026", "07/11/2026", "Refusée", "", ""),
    ("Maison Vert", "Chargée de communication", "Lille", "02/11/2026", "12/11/2026", "Acceptée", "18/11/2026", "Signer la convention"),
]
cls = {"Acceptée": "ok", "Refusée": "ko", "Entretien": "ent"}
rows = "".join(
    f'<tr class="{cls.get(l[5], "")}"><th>{i}</th><td>{l[0]}</td><td>{l[1]}</td><td>{l[2]}</td><td class="n">{l[3]}</td><td class="n">{l[4]}</td><td>{l[5]}</td><td class="n">{l[6]}</td><td class="{"rel" if l[7]=="Relancer" else ""}">{l[7]}</td></tr>'
    for i, l in enumerate(lignes, 2))
vides = "".join(f'<tr><th>{i}</th>' + "<td></td>" * 8 + "</tr>" for i in range(8, 12))
html = f"""<!doctype html><meta charset="utf-8"><style>
body{{margin:0;font:13px Calibri,Carlito,Arial,sans-serif;background:#fff}}
.bar{{background:#f3f3f3;border-bottom:1px solid #d4d4d4;padding:6px 10px;color:#444;font-size:12px}} .bar b{{color:#107c41}}
table{{border-collapse:collapse;width:100%}} th,td{{border:1px solid #e1e1e1;padding:4px 7px;white-space:nowrap;height:18px}}
tbody th,thead th{{background:#f3f3f3;color:#666;font-weight:400;text-align:center;width:26px}}
tr.h td{{background:#4ea72e;color:#fff;font-weight:700}}
tbody tr:nth-child(odd):not(.h) td{{background:#e8f3e3}}
td.n{{text-align:right}}
tr.ok td{{background:#c6efce!important;color:#006100;font-weight:700}} tr.ko td{{background:#ededed!important;color:#7f7f7f}}
tr.ent td{{background:#ddebf7!important;color:#1f4e79}} td.rel{{background:#fce4d6!important;color:#c65911;font-weight:700}}
.tabs{{display:flex;gap:2px;border-top:1px solid #d4d4d4;background:#f3f3f3;padding:0 10px;font-size:12px}}
.tabs span{{padding:5px 14px;color:#555}} .tabs .on{{background:#fff;color:#107c41;font-weight:700;border-bottom:2px solid #107c41}}
</style><div class="bar"><b>Suivi des candidatures de stage</b> — feuille Candidatures, exemple au 29/11/2026 (colonnes Contact, E-mail et Notes non affichées)</div>
<table><thead><tr><th></th>{"".join(f"<th>{c}</th>" for c in "ABCDEFGHI")}</tr></thead><tbody>
<tr class="h"><th>1</th><td>Entreprise</td><td>Poste</td><td>Ville</td><td>Envoyée le</td><td>Relance le</td><td>Statut</td><td>Entretien le</td><td>À faire</td></tr>
{rows}{vides}</tbody></table>
<div class="tabs"><span>Mode d'emploi</span><span class="on">Candidatures</span><span>Bilan</span></div>"""
bilan = """<!doctype html><meta charset="utf-8"><style>
body{margin:0;font:14px Calibri,Carlito,Arial,sans-serif;background:#fff;padding:18px 22px}
h1{color:#147347;font-size:22px;margin:0 0 14px} table{border-collapse:collapse;min-width:330px}
td,th{padding:5px 10px;border-bottom:1px solid #d1d5db;text-align:left} th{background:#147347;color:#fff}
td:last-child{text-align:right} .t td{font-weight:700} .k td:last-child{color:#147347;font-weight:700}
.y{background:#fff2cc;font-weight:700} small{color:#6b7280;font-style:italic}
</style><h1>Bilan des candidatures</h1><table>
<tr><th>Statut</th><th>Nombre</th></tr><tr><td>À envoyer</td><td>1</td></tr><tr><td>Envoyée</td><td>2</td></tr>
<tr><td>Relancée</td><td>0</td></tr><tr><td>Entretien</td><td>1</td></tr><tr><td>Acceptée</td><td>1</td></tr><tr><td>Refusée</td><td>1</td></tr>
<tr class="t"><td>Total</td><td>6</td></tr></table><br><table>
<tr><td>Délai de relance (jours)</td><td class="y">10</td></tr><tr><td>Candidatures envoyées</td><td>5</td></tr>
<tr><td>Réponses reçues</td><td>3</td></tr><tr class="k"><td>Taux de réponse</td><td>60%</td></tr>
<tr class="k"><td>À relancer aujourd'hui</td><td>1</td></tr></table>"""
for nom, h, w in (("c1", html, 1100), ("c2", bilan, 520)):
    open(f"{tmp}/{nom}.html", "w").write(h)
js = f"""const {{chromium}}=require('playwright');(async()=>{{const b=await chromium.launch();
for(const [n,w] of [['c1',1100],['c2',520]]){{const p=await b.newPage({{viewport:{{width:w,height:200}},deviceScaleFactor:2}});
await p.goto('file://{tmp}/'+n+'.html');await p.screenshot({{path:'{tmp}/'+n+'.png',fullPage:true}});}}await b.close();}})();"""
open(f"{tmp}/s.js", "w").write(js)
subprocess.run(["node", f"{tmp}/s.js"], check=True)
webp(f"{tmp}/c1.png", "candidatures-1.webp", 1100)
webp(f"{tmp}/c2.png", "candidatures-2.webp", 520)
print(sorted(os.listdir(OUT)))
