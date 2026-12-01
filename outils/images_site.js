/* Icônes du site (PNG) et images de partage (src/og/*.png, 1200 × 630), dessinées en HTML puis capturées.
   Lancer : node outils/images_site.js  (Playwright préinstallé). Couleurs : bleu nuit #2f4b7c, bleu clair #8fb0da. */
const {chromium}=require("playwright");const fs=require("fs"),path=require("path");
const R=path.resolve(__dirname,"..");const F="file://"+R+"/src/fonts/";
const SVG=fs.readFileSync(R+"/src/favicon.svg","utf8");
const SQUARE=SVG.replace('rx="11"','rx="0"');
const css=`@font-face{font-family:B;src:url(${F}bricolage-grotesque-latin-1.woff2);font-weight:600 800}
@font-face{font-family:I;src:url(${F}instrument-sans-latin-3.woff2);font-weight:400 600}
@font-face{font-family:M;src:url(${F}jetbrains-mono-latin-5.woff2)}
*{box-sizing:border-box}body{margin:0}`;
const OG={
 site:["Vos logiciels,","Leçons animées et gratuites : Excel, Word, PowerPoint et les bases de l'ordinateur.","sheet"],
 excel:["Excel,","Leçons animées et gratuites : formules, graphiques, tableaux croisés dynamiques.","sheet"],
 word:["Word,","Leçons animées et gratuites : styles, sommaire, rapport de stage et mémoire.","page"],
 powerpoint:["PowerPoint,","Leçons animées et gratuites : diapositives claires et soutenance réussie.","slide"],
 informatique:["L'ordinateur,","Leçons animées et gratuites : fichiers, PDF, Gmail et Windows au quotidien.","files"]};
const cur=`<svg style="position:absolute;width:34px" viewBox="0 0 24 24"><path d="M5 3v16l4-3.6 3 6.1 2.8-1.3-2.9-5.9 5.4-.3z" fill="#1b2433" stroke="#fff" stroke-width="1.3" stroke-linejoin="round"/></svg>`;
const ILL={
 sheet:`<div class="card" style="width:430px"><div class="fx"><i>B5</i> =SOMME(B2:B4)</div><table><tr><th></th><th>A</th><th>B</th></tr>
<tr><th>1</th><td><b>Poste</b></td><td><b>Montant</b></td></tr><tr><th>2</th><td>Loyer</td><td class="n">450,00 €</td></tr><tr><th>3</th><td>Courses</td><td class="n">220,00 €</td></tr><tr><th>4</th><td>Transport</td><td class="n">60,00 €</td></tr><tr><th>5</th><td><b>Total</b></td><td class="n act">730,00 €</td></tr></table>
<div style="position:absolute;left:330px;top:262px">${cur}</div></div>`,
 page:`<div class="card" style="width:330px;height:420px;padding:44px 34px"><div class="h">I. Introduction</div><div class="l"></div><div class="l"></div><div class="l s"></div>
<div class="h">II. Présentation</div><div class="h2">1) Le service</div><div class="l"></div><div class="l"></div><div class="l s"></div><div style="position:absolute;bottom:22px;left:0;right:0;text-align:center;font:600 16px I;color:#5a687d">3</div></div>`,
 slide:`<div class="card" style="width:470px;height:265px;padding:30px 34px;border-left:10px solid #2f4b7c"><div class="h" style="font-size:28px">Résultats du stage</div>
<div style="display:flex;align-items:flex-end;gap:22px;height:140px;margin-top:20px">${[50,80,110,140].map(h=>`<i style="width:52px;height:${h}px;background:#2f4b7c;border-radius:4px 4px 0 0;opacity:${.55+h/400}"></i>`).join("")}<div style="margin-left:14px;font:600 18px I;color:#5a687d">+18 %</div></div></div>`,
 files:`<div style="position:relative;width:440px;height:330px"><div class="card" style="position:absolute;left:0;top:30px;width:300px;padding:22px">
${["Rapport de stage.pdf","CV DURAND Léa.pdf","Photos du salon"].map((n,i)=>`<div style="display:flex;gap:12px;align-items:center;padding:10px 0;font:500 18px I;color:#1b2433"><i style="width:30px;height:36px;border-radius:5px;background:${i<2?"#d9534f":"#e8b64c"};opacity:.85"></i>${n}</div>`).join("")}</div>
<div class="card" style="position:absolute;right:0;bottom:0;width:250px;padding:20px;font:500 16px I;color:#1b2433"><b style="font:700 18px B">Nouveau message</b><div style="margin-top:10px;color:#5a687d">À : rh@lumen.fr</div><div style="margin-top:8px;color:#2f4b7c">📎 CV DURAND Léa.pdf</div></div></div>`};
function og(k){const [t,sub,ill]=OG[k];return`<!doctype html><meta charset="utf-8"><style>${css}
body{width:1200px;height:630px;background:#f4f6fa;color:#1b2433;font-family:I;position:relative;overflow:hidden}
.lg{position:absolute;left:80px;top:64px;display:flex;align-items:center;gap:16px;font:800 34px B;letter-spacing:-.01em}.lg svg{width:58px;height:58px}.lg span{color:#2f4b7c}
h1{position:absolute;left:80px;top:${k==="site"?300:300}px;margin:0;font:800 ${t.length>12?76:88}px/1 B;letter-spacing:-.03em;width:640px}h1 em{font-style:normal;color:#2f4b7c;display:block}
p{position:absolute;left:80px;top:510px;margin:0;font:400 27px/1.35 I;color:#5a687d;width:600px}
.ill{position:absolute;right:80px;top:50%;transform:translateY(-50%)}
.card{position:relative;background:#fff;border:1px solid #d6dde8;border-radius:18px;box-shadow:0 24px 50px -24px rgba(20,30,60,.35);overflow:hidden}
.fx{font:15px M;padding:12px 16px;border-bottom:1px solid #d6dde8}.fx i{font-style:normal;color:#5a687d;margin-right:12px}
table{border-collapse:collapse;width:100%;font:17px I}th,td{border:1px solid #d6dde8;height:40px;padding:0 12px}th{background:#f4f6fa;color:#5a687d;font-weight:500;font-size:14px;width:36px}
td.n{text-align:right;font:15px M}td.act{outline:3px solid #2f4b7c;outline-offset:-3px;background:#e4eaf4;font-weight:700}
.h{font:600 26px I;color:#2f4b7c;margin:6px 0 14px}.h2{font:500 20px I;color:#2f4b7c;margin:-4px 0 12px}.l{height:10px;border-radius:5px;background:#e1e6ee;margin:0 0 12px}.l.s{width:55%;margin-bottom:28px}
</style><div class="lg">${SVG}<div>Clic par <span>clic</span></div></div><h1>${t}<em>clic par clic.</em></h1><p>${sub}</p><div class="ill">${ILL[ill]}</div>`;}
(async()=>{const b=await chromium.launch();
  for(const [f,s,svg] of [["favicon-48",48,SVG],["favicon-192",192,SVG],["apple-touch-icon",180,SQUARE],["icon-512",512,SQUARE]]){
    const p=await b.newPage({viewport:{width:s,height:s}});await p.setContent(`<style>body{margin:0;background:transparent}svg{width:${s}px;height:${s}px;display:block}</style>${svg}`);
    await p.screenshot({path:`${R}/src/${f}.png`,omitBackground:true});await p.close();}
  for(const k of Object.keys(OG)){const p=await b.newPage({viewport:{width:1200,height:630}});const tmp=require("os").tmpdir()+`/og-${k}.html`;fs.writeFileSync(tmp,og(k));await p.goto("file://"+tmp);await p.evaluate(()=>document.fonts.ready);await p.waitForTimeout(200);
    await p.screenshot({path:`${R}/src/og/og-${k}.png`});await p.close();}
  await b.close();console.log("icônes et images de partage écrites");})();
