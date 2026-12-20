// Génère le site : node build.mjs
// Entrées : content/logiciels.json, content/<logiciel>/ (leçons), src/ (style et scripts), site.json.
// Sorties : index.html, <logiciel>/, assets/, fichiers/, sitemap.xml, 404.html
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import {lessonWorkbook,buildXlsx} from "./src/xlsx.mjs";

const SITE=JSON.parse(fs.readFileSync("site.json","utf8"));
const LV={1:"Débutant",2:"Intermédiaire",3:"Avancé"};
const esc=s=>String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const norm=s=>s.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
const strip=s=>s.replace(/<[^>]+>/g,"").replace(/&amp;/g,"&").replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&nbsp;/g," ");
const readJson=f=>JSON.parse(fs.readFileSync(f,"utf8"));
/* Numéro de version des fichiers CSS et JS : le navigateur recharge la nouvelle version après chaque publication */
const VER={};const ver=n=>VER[n]??=(()=>{const src=n==="app.css"?"src/style.css":`src/${n}`;return fs.existsSync(src)?crypto.createHash("sha1").update(fs.readFileSync(src)).digest("hex").slice(0,8):"0";})();
const write=(f,s)=>{fs.mkdirSync(path.dirname(f),{recursive:true});if(f.endsWith(".html")){s=s.replace(/assets\/([\w-]+\.(?:css|js))"/g,(m,n)=>`assets/${n}?v=${ver(n)}"`);
    if(f!=="404.html")s=s.replace("</body>",`<footer class="sfoot"><a href="${SITE.url}mentions-legales/">Mentions légales et confidentialité</a><span>Site indépendant, non affilié à Microsoft.</span><a class="inst" href="#" data-install hidden>Installer l'application</a><span class="inst-hint" hidden>Sur iPhone : touchez Partager, puis « Sur l'écran d'accueil ».</span></footer>\n</body>`);}fs.writeFileSync(f,s);};
const bars=n=>`<span class="lvl" role="img" title="${LV[n]}" aria-label="${LV[n]}">${[1,2,3].map(k=>`<i class="${k<=n?"on":""}"></i>`).join("")}</span>`;
const kbd=x=>x.split(" + ").map(k=>`<kbd>${esc(k)}</kbd>`).join(" + ");
const ico=c=>`<svg viewBox="0 0 24 24">${c.icone}</svg>`;

/* ---------- lecture du contenu ---------- */
const SOFTS=readJson("content/logiciels.json");

const SWN={word:"Word",excel:"Excel",powerpoint:"PowerPoint",informatique:"Bases de l'informatique",multi:"Excel et Word"};
const NOUVEAUTES=fs.existsSync("content/nouveautes.json")?readJson("content/nouveautes.json"):[];
const GLOSSAIRE=fs.existsSync("content/glossaire.json")?readJson("content/glossaire.json"):[];
const TRAD_ID="traduire-une-formule-anglais-francais";
const BESOIN_ID="quelle-fonction-utiliser";
const RESERVED=new Set(["assets","fichiers","parcours","index","exercices","fonctions-francais-anglais",TRAD_ID,BESOIN_ID]);
function loadSoft(sw){
  const base=`content/${sw.id}`;
  const cats=readJson(`${base}/categories.json`);
  const lessons=[];
  for(const d of fs.readdirSync(base).filter(d=>/^\d+-/.test(d)).sort()){
    const cat=cats.find(c=>d.endsWith("-"+c.id));
    if(!cat)throw new Error(`${base}/${d} : aucune catégorie correspondante dans categories.json`);
    for(const f of fs.readdirSync(`${base}/${d}`).filter(f=>f.endsWith(".json")).sort()){
      const l=readJson(`${base}/${d}/${f}`);
      for(const k of ["id","titre","niveau","resume","syntaxe","arguments","etapes"])if(l[k]===undefined)throw new Error(`${d}/${f} : champ « ${k} » manquant`);
      if(!/^[a-z0-9-]+$/.test(l.id)||RESERVED.has(l.id))throw new Error(`${d}/${f} : id invalide « ${l.id} »`);
      if(ALL.some(x=>x.id===l.id)||lessons.some(x=>x.id===l.id))throw new Error(`${d}/${f} : id « ${l.id} » déjà utilisé`);
      l.cat=cat;l.sw=sw;lessons.push(l);
    }
  }
  lessons.sort((a,b)=>cats.indexOf(a.cat)-cats.indexOf(b.cat));
  const parcours=fs.existsSync(`${base}/parcours.json`)?readJson(`${base}/parcours.json`):[];
  parcours.forEach(p=>{
    if(!/^[a-z0-9-]+$/.test(p.id))throw new Error(`${base}/parcours.json : id invalide « ${p.id} »`);
    p.items=p.lecons.map(id=>{const l=lessons.find(x=>x.id===id);if(!l)throw new Error(`parcours « ${p.id} » : leçon « ${id} » introuvable`);return l;});
  });
  const NO_FILE=new Set(["erreurs","feuilles","dyn"]);
  lessons.forEach(l=>{l.hasFile=!!sw.fichiers&&!NO_FILE.has(l.cat.id)&&l.id!=="lambda"&&!l.etapes.some(s=>s.spill)&&l.etapes.some(s=>s.f&&s.f[0]==="=");});
  ALL.push(...lessons);
  /* exercices interactifs (facultatifs) */
  const exercices=fs.existsSync(`${base}/exercices.json`)?readJson(`${base}/exercices.json`):[];
  exercices.forEach(x=>{
    if(!/^[a-z0-9-]+$/.test(x.id)||RESERVED.has(x.id)||lessons.some(l=>l.id===x.id))throw new Error(`exercices.json : id invalide ou déjà utilisé « ${x.id} »`);
    x.l=lessons.find(l=>l.id===x.lecon);if(!x.l)throw new Error(`exercice « ${x.id} » : leçon « ${x.lecon} » introuvable`);
    if(!x.solution||x.solution[0]!=="=")throw new Error(`exercice « ${x.id} » : solution manquante`);
    (x.l.exos=x.l.exos||[]).push(x);
  });
  /* noms anglais des fonctions (facultatif) */
  const fonctions=fs.existsSync(`${base}/fonctions.json`)?readJson(`${base}/fonctions.json`):[];
  if(fonctions.length){const byFr=new Map(fonctions.map(f=>[f.fr,f]));
    const toks=t=>(t.match(/[A-Z][A-Z0-9.]*[A-Z0-9]|[A-Z]{2,}/g)||[]).filter(x=>byFr.has(x));
    lessons.forEach(l=>{let fs_=toks(l.titre);if(!fs_.length&&/^=/.test(l.syntaxe)&&!["erreurs","feuilles"].includes(l.cat.id)&&l.id!=="somme-cumulee")fs_=toks(l.syntaxe);l.en=[...new Set(fs_)].map(x=>byFr.get(x));});
    fonctions.forEach(f=>{f.l=lessons.find(l=>toks(l.titre).includes(f.fr))||lessons.find(l=>/^=/.test(l.syntaxe)&&toks(l.syntaxe).includes(f.fr));});}
  /* « Quelle fonction utiliser ? » (facultatif) */
  const besoins=fs.existsSync(`${base}/besoins.json`)?readJson(`${base}/besoins.json`):[];
  besoins.forEach(g=>g.items.forEach(it=>{const l=lessons.find(x=>x.id===it[4]);if(!l)throw new Error(`besoins.json : leçon « ${it[4]} » introuvable`);it.l=l;}));
  return{sw,cats,lessons,parcours,exercices,fonctions,besoins};
}
const ALL=[];
const LIENS=fs.existsSync("content/liens-logiciels.json")?readJson("content/liens-logiciels.json"):[]; /* paires de leçons liées entre logiciels, dans les deux sens */
const CTX=SOFTS.filter(sw=>sw.disponible).map(loadSoft);
const PICO='<path d="M5 19c3 0 3-6 7-6s4-6 7-6"/><circle cx="5" cy="19" r="2"/><circle cx="19" cy="7" r="2"/>';

/* ---------- gabarits ---------- */
const FONTS="";
const THEME=`<script>document.documentElement.classList.add("js");try{var t=localStorage.getItem("cpc-theme");if(t==="dark"||t==="light")document.documentElement.dataset.theme=t}catch(e){}try{if(localStorage.getItem("cpc-lisible")==="1")document.documentElement.dataset.lisible="1"}catch(e){}</script>`;
/* Titre de 60 caractères au plus : au-delà, Google le coupe. On raccourcit pas à pas, sans changer l'adresse. */
function fitTitle(full){const sfx=` | ${SITE.nom}`,ok=x=>x.length<=60;let b=full.endsWith(sfx)?full.slice(0,-sfx.length):full;
  const steps=[x=>x,x=>x.replace(/ – (\S+) en animation$/," dans $1"),x=>x.replace(/ en \d+ leçons animées$/,""),
    x=>x.replace(/( :|,)? (tutoriel animé( pour débutant)?|exemple animé pas à pas|expliqués en animation|en animation|cas pratique animé( pas à pas)?)$/,"")];
  for(const f of steps){b=f(b);if(ok(b+sfx))return b+sfx;}
  if(ok(b))return b;const i=b.lastIndexOf(" : ");if(i>=20)b=b.slice(0,i);return ok(b+sfx)?b+sfx:b;}
function ogImage(url){const m=SOFTS.find(x=>url.startsWith(SITE.url+x.id+"/"));return`${SITE.url}assets/${m&&fs.existsSync(`src/og/og-${m.id}.png`)?`og-${m.id}.png`:"og-site.png"}`;}
const LOGO=`<svg viewBox="0 0 40 40"><rect width="40" height="40" rx="11" fill="#2f4b7c"/><path d="M27.5 9.5a9 9 0 0 1 3 4.5M24 6.8a13 13 0 0 1 6 3" stroke="#8fb0da" stroke-width="2.4" fill="none" stroke-linecap="round"/><path d="M12 10v20l5-4.8 3.6 7.3 3.4-1.6-3.6-7.1 6.6-.4z" fill="#fff" stroke="#fff" stroke-width="1.2" stroke-linejoin="round"/></svg>`;
function head({title,desc,url,root,ld,extra="",noindex=false}){title=fitTitle(title);
  return `<!doctype html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>${esc(title)}</title>
<meta name="description" content="${esc(desc)}">
<link rel="canonical" href="${url}">
<meta name="robots" content="${noindex?"noindex,nofollow":"index,follow"}">
<meta property="og:type" content="website">
<meta property="og:locale" content="fr_FR">
<meta property="og:site_name" content="${esc(SITE.nom)}">
<meta property="og:title" content="${esc(title)}">
<meta property="og:description" content="${esc(desc)}">
<meta property="og:url" content="${url}">
<meta property="og:image" content="${ogImage(url)}">
<meta property="og:image:width" content="1200">
<meta property="og:image:height" content="630">
<meta name="twitter:card" content="summary_large_image">
${extra}<script type="application/ld+json">${JSON.stringify(ld).replace(/</g,"\\u003c")}</script>
${THEME}
${FONTS}
<link rel="icon" href="${root}assets/favicon.svg" type="image/svg+xml">
<link rel="icon" href="${root}assets/favicon-48.png" sizes="48x48" type="image/png">
<link rel="icon" href="${root}assets/favicon-192.png" sizes="192x192" type="image/png">
<link rel="apple-touch-icon" href="${root}assets/apple-touch-icon.png">
<link rel="manifest" href="${root}manifest.webmanifest">
<link rel="preload" href="${root}assets/fonts/instrument-sans-latin-3.woff2" as="font" type="font/woff2" crossorigin>
<link rel="preload" href="${root}assets/fonts/bricolage-grotesque-latin-1.woff2" as="font" type="font/woff2" crossorigin>
<link rel="stylesheet" href="${root}assets/app.css">
${SITE.goatcounter?`<script data-goatcounter="https://${SITE.goatcounter}.goatcounter.com/count" async src="https://gc.zgo.at/count.js"></script>\n`:""}</head>
<body>
<a class="skip" href="#contenu">Aller au contenu</a>
<div class="wrap">
  <header class="topbar"><a class="brand" href="${root||"./"}"><span class="logo" aria-hidden="true">${LOGO}</span><span>Clic par <span class="b2">clic</span></span></a><div class="tbtns"><button class="theme" id="share" type="button" data-share aria-label="Partager cette page"><svg viewBox="0 0 16 16"><path d="M12 10.5a2.4 2.4 0 0 0-1.9.9L6.3 9.3a2.4 2.4 0 0 0 0-1.6l3.8-2.1A2.4 2.4 0 1 0 9.6 4.2L5.8 6.3a2.4 2.4 0 1 0 0 3.4l3.8 2.1a2.4 2.4 0 1 0 2.4-1.3z"/></svg><span class="tl">Partager</span></button><button class="theme" id="lisible" type="button" aria-pressed="false" title="Texte plus grand et plus espacé"><span class="aa" aria-hidden="true">Aa</span><span class="tl">Texte agrandi</span></button><button class="theme" id="theme" type="button" aria-label="Passer en mode sombre"><svg viewBox="0 0 16 16"><path d="M6.2 1.2a7 7 0 1 0 8.6 8.6 5.6 5.6 0 0 1-8.6-8.6z"/></svg><span class="tl">Mode sombre</span></button></div></header><span id="contenu" tabindex="-1"></span>
`;}

/* ---------- accueil ---------- */
function softHome(ctx){const{sw,cats,lessons,parcours:PARCOURS}=ctx;
  const url=`${SITE.url}${sw.id}/`;
  const title=`${sw.titreSeo} | ${SITE.nom}`;
  const desc=cutDesc(sw.descSeo);
  const ld={"@context":"https://schema.org","@type":"Course",name:`${SITE.nom} : apprendre ${sw.nom} en animation`,description:desc,inLanguage:"fr",isAccessibleForFree:true,url,provider:{"@type":"Organization",name:SITE.nom,url:SITE.url}};
  const crumbs={"@context":"https://schema.org","@type":"BreadcrumbList",itemListElement:[{"@type":"ListItem",position:1,name:SITE.nom,item:SITE.url},{"@type":"ListItem",position:2,name:sw.nom,item:url}]};
  const sections=cats.map(c=>{
    const g=lessons.filter(l=>l.cat===c);if(!g.length)return"";
    const cards=g.map(l=>`<a class="card" href="${l.id}/" data-id="${l.id}" data-c="${c.id}" data-l="${l.niveau}" data-s="${esc(norm(`${l.titre} ${l.resume} ${l.motsCles||""} ${c.nom} ${(l.en||[]).map(f=>f.en).join(" ")}`))}"><span class="cn">${esc(l.titre)}</span><span class="cd">${esc(l.resume)}</span><span class="cf">${bars(l.niveau)}<span>${l.etapes.length} étapes</span></span></a>`).join("\n");
    return `<section class="sec" id="theme-${c.id}" style="--k:var(--${c.couleur})"><h2><span class="ico" aria-hidden="true">${ico(c)}</span><span class="st">${esc(c.nom)}<small>${g.length} leçon${g.length>1?"s":""}</small></span></h2><div class="cards">\n${cards}\n</div></section>`;
  }).join("\n");
  const fams=[...new Set(cats.map(c=>c.famille||"Rubriques"))];
  const tiles=fams.filter(f=>cats.some(c=>(c.famille||"Rubriques")===f&&lessons.some(l=>l.cat===c))).map(f=>`<section class="fam"><h2>${esc(f)}</h2><div class="tgrid">
${cats.filter(c=>(c.famille||"Rubriques")===f).map(c=>{const n=lessons.filter(l=>l.cat===c).length;return n?`<a class="tile" href="#theme-${c.id}" data-c="${c.id}" data-n="${n}" style="--k:var(--${c.couleur})"><span class="ico" aria-hidden="true">${ico(c)}</span><span class="tt"><b>${esc(c.nom)}</b><small>${n} leçon${n>1?"s":""}</small></span><span class="tp" aria-hidden="true"><i></i></span></a>`:"";}).join("\n")}
</div></section>`).join("\n");
  const first=lessons[0];
  return head({title,desc,url,root:"../",ld,extra:jsonld(crumbs),noindex:sw.disponible!==true})+`  <main id="home">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span aria-hidden="true">›</span><span>${esc(sw.nom)}</span></nav>
    <header class="hero">
      <h1>${sw.titreHero}</h1>
      <p>${esc(sw.intro)}</p>
    </header>
    <div class="tools">
      <input id="q" type="search" placeholder="Rechercher une leçon : ${esc(sw.exemplesRecherche||"")}" aria-label="Rechercher une leçon">
      <div class="chips" id="levels" role="group" aria-label="Filtrer par niveau"><button class="chip" data-v="0" aria-pressed="true">Tous niveaux</button>${[1,2,3].map(n=>`<button class="chip" data-v="${n}" aria-pressed="false">${LV[n]}</button>`).join("")}</div>
    </div>
    <a class="resume" id="resume" href="${first.id}/${(()=>{const P=PARCOURS.find(x=>x.lecons[0]===first.id);return P?`?parcours=${P.id}`:"";})()}"><span><small>Par où commencer ?</small><b>${esc(first.titre)}</b></span><span aria-hidden="true">→</span></a>
    ${favBlock("../",sw.id)}
    ${PARCOURS.length?`<section class="routes" id="routes"><h2>Parcours guidés</h2><div class="rgrid">
${PARCOURS.map(p=>`<a class="route" href="parcours/${p.id}/" data-ids="${p.lecons.join(" ")}" style="--k:var(--${p.couleur})"><span class="rh"><span class="ico" aria-hidden="true"><svg viewBox="0 0 24 24">${PICO}</svg></span><span><b>${esc(p.titre)}</b><small>${esc(p.pour)}</small></span></span><span class="rd">${esc(p.resume)}</span><span class="rf"><span class="rn">${p.items.length} leçons</span><span class="tp"><i></i></span></span></a>`).join("\n")}
</div></section>`:""}
    ${modTile("../",sw.id)}
    ${askLine(sw.id)}
    ${(ctx.besoins||[]).length?`<a class="xhub" href="${BESOIN_ID}/"><span class="xlk-i" aria-hidden="true">ƒ</span><span><small>Outil gratuit</small><b>Quelle fonction utiliser ? Trouvez la bonne formule selon votre besoin</b></span><span aria-hidden="true">→</span></a>`:""}
    ${(GLOS[sw.id]||[]).length?`<a class="xhub" href="${TRAD_ID}/"><span class="xlk-i" aria-hidden="true">⇄</span><span><small>Outil gratuit</small><b>Traduire une formule anglaise en français (et inversement)</b></span><span aria-hidden="true">→</span></a>`:""}
    ${(GLOS[sw.id]||[]).length?`<a class="xhub" href="fonctions-francais-anglais/"><span class="xlk-i" aria-hidden="true">⇄</span><span><small>Traduction</small><b>Les fonctions ${esc(sw.nom)} en français et en anglais</b></span><span aria-hidden="true">→</span></a>`:""}
    ${(EXOS[sw.id]||[]).length?`<a class="xhub" href="exercices/"><span class="xlk-i" aria-hidden="true">✎</span><span><small>Exercices interactifs</small><b>S'entraîner : tapez la formule, le site corrige</b></span><span aria-hidden="true">→</span></a>`:""}
    <div id="tiles">
${tiles}
    </div>
    <div id="list">
    <a class="back" id="backHome" href="#">← Toutes les rubriques</a>
${sections}
    <p class="empty" id="none" hidden>Aucune leçon ne correspond à votre recherche. ${askLink(sw.id,"Demandez-la",true)}</p>
    </div>
  </main>
</div>
<script src="../assets/app.js"></script>
<script src="../assets/home.js"></script>
</body>
</html>
`;}

/* ---------- accueil général ---------- */
const jsonld=o=>`<script type="application/ld+json">${JSON.stringify(o).replace(/</g,"\\u003c")}</script>\n`;
function qList(){return fs.existsSync("content/questions.json")?readJson("content/questions.json"):[];}
/* tuile « Modèles à télécharger » : accueil général (tous les modèles) ou accueil d'un logiciel (les siens) */
/* « Demander une leçon » : nouvelle issue GitHub préremplie (le texte cherché est ajouté au titre au clic, voir src/app.js) */
const ASK_BASE="https://github.com/mehdinourreddine62/clic-par-clic/issues/new?body="+encodeURIComponent("Logiciel et sujet de la leçon souhaitée :\n\nPourquoi (devoir, stage, mémoire…) :\n")+"&title=";
const askLink=(where,txt="Demandez-la",q=false)=>`<a class="ask" data-ask="${where}"${q?" data-ask-q":""} data-base="${ASK_BASE}${encodeURIComponent("Demande de leçon : ")}" href="${ASK_BASE}${encodeURIComponent("Demande de leçon")}" target="_blank" rel="noopener">${txt}</a>`;
const askLine=where=>`<p class="askline">Une leçon manque ? ${askLink(where,"Demandez-la")} (gratuit, avec un compte GitHub).</p>`;
function modTile(root,swId){
  if(!fs.existsSync("content/modeles.json"))return"";
  const M=readJson("content/modeles.json").filter(m=>!swId||m.logiciel===swId);if(!M.length)return"";
  const nom=f=>({docx:"Word",xlsx:"Excel",pptx:"PowerPoint"})[f.split(".").pop()];
  const one=M.length===1,href=one?`${root}modeles/${M[0].id}/`:`${root}modeles/`;
  const txt=one?`${esc(M[0].resume)}`:`${M.map(m=>esc(m.court||m.titre)+" ("+nom(m.fichier)+")").join(" · ")}. Prêts à remplir, réglés comme dans les leçons.`;
  return`<a class="mtile" href="${href}"><span class="mt-txt"><small>Gratuit, sans inscription</small><b>${one?`Modèle à télécharger : ${esc((M[0].court||M[0].titre).toLowerCase())}`:"Modèles à télécharger"}</b><span>${txt}</span><span class="mt-go">${one?"Voir le modèle":"Voir les modèles"} <span aria-hidden="true">→</span></span></span><span class="mt-img" aria-hidden="true">${(one?M[0].apercus.slice(0,2).map(a=>a[0]):M.slice(0,3).map(m=>m.apercus[0][0])).map(f=>`<img src="${root}fichiers/modeles/${f}" alt="" width="200" height="150" loading="lazy" decoding="async">`).join("")}</span></a>`;}
/* tuile « Outils gratuits » de l'accueil général : traducteur, fonctions en anglais, exercices */
function toolsTile(){
  const ex=CTX.find(c=>c.sw.id==="excel");if(!ex||ex.sw.disponible!==true)return"";
  const T=[];if((ex.besoins||[]).length)T.push([`excel/${BESOIN_ID}/`,"ƒ","Quelle fonction utiliser ?","Choisissez votre besoin (compter, chercher, calculer un âge…) : la bonne fonction et un exemple."]);
  T.push([`excel/${TRAD_ID}/`,"⇄","Traduire une formule","Collez une formule anglaise (VLOOKUP, IF…) : elle est traduite en français, séparateurs compris."]);
  if((ex.fonctions||[]).length)T.push(["excel/fonctions-francais-anglais/","Aa","Fonctions en français et en anglais",`Les ${ex.fonctions.length} fonctions Excel les plus utilisées dans les deux langues.`]);
  if(GLOSSAIRE.length)T.push(["glossaire/","?","Glossaire",`${GLOSSAIRE.length} mots d'Excel, Word, PowerPoint et de l'ordinateur, expliqués simplement.`]);
  if(NOUVEAUTES.length)T.push(["nouveautes/","★","Nouveautés","Les dernières leçons et les derniers outils ajoutés au site."]);
  if((ex.exercices||[]).length)T.push(["excel/exercices/","✎","Exercices Excel interactifs","Tapez la formule, le site corrige aussitôt."]);
  return`<section class="otile" aria-labelledby="outils-t"><h2 class="lbl" id="outils-t">Outils gratuits</h2><div class="ogrid">${T.map(([h,i,t,d])=>`<a class="ocard" href="${h}"><span class="oi" aria-hidden="true">${i}</span><span><b>${esc(t)}</b><small>${esc(d)}</small></span><span class="og" aria-hidden="true">→</span></a>`).join("")}</div></section>`;}
/* démonstration animée de l'accueil (CSS seul, décorative) */
const LEA=`<svg viewBox="0 0 44 44"><circle cx="22" cy="22" r="22" fill="#e4eaf4"/><path d="M9 44c1-9 6-13 13-13s12 4 13 13z" fill="#2f4b7c"/><circle cx="22" cy="19" r="8.5" fill="#e9b99a"/><path d="M13 20c-1-8 4-12 9.5-12C29 8 32 12 31 20c-2-4-5-6-9-6.5-3 2.5-6 4.5-9 6.5zM13 20c-1 6 0 11 2 13l2-9zM31 20c1 6 0 11-2 13l-2-9z" fill="#3b2a22"/></svg>`;
const DEMO=`<div class="hdemo" aria-hidden="true"><div class="hd-bar"><i></i><i></i><i></i><span>Démonstration</span></div>
<div class="hd-fx"><b>B5</b><span class="f1">=SOMME(</span><span class="f2">=SOMME(B2:B4)</span></div>
<div class="hd-grid"><table><colgroup><col style="width:30px"><col style="width:130px"><col></colgroup><tr><th></th><th>A</th><th>B</th></tr><tr><th>1</th><td><b>Poste</b></td><td><b>Montant</b></td></tr>
<tr><th>2</th><td>Loyer</td><td class="n">450,00 €</td></tr><tr><th>3</th><td>Courses</td><td class="n">220,00 €</td></tr><tr><th>4</th><td>Transport</td><td class="n">60,00 €</td></tr>
<tr><th>5</th><td><b>Total</b></td><td class="n hd-b5"><span class="c1">=SOMME(</span><span class="c2">=SOMME(B2:B4)</span><span class="c3">730,00 €</span></td></tr></table>
<span class="hd-sel"></span><span class="hd-rip"></span><svg class="hd-cur" viewBox="0 0 24 24"><path d="M5 3v16l4-3.6 3 6.1 2.8-1.3-2.9-5.9 5.4-.3z"/></svg></div>
<div class="hd-say">${LEA}<span><b>Léa</b> · Tapez =SOMME, sélectionnez B2 à B4, puis Entrée : le total s'affiche.</span></div></div>`;
/* « Mes leçons » : rendu immédiat (script en ligne) pour ne pas décaler la page après l'affichage */
const favBlock=(root,sw)=>`<section id="favs" class="favs" hidden aria-labelledby="favs-t"></section><script>(function(r,sw){try{var v=JSON.parse(localStorage.getItem("cpc-favoris")||"[]");if(sw)v=v.filter(function(f){return f.sw===sw});if(!v.length)return;var s=document.getElementById("favs"),e=function(t){return String(t).replace(/[&<>"]/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]})};s.innerHTML='<h2 class="lbl" id="favs-t">Mes leçons</h2><div class="fgrid">'+v.map(function(f){return'<a class="fcard" href="'+r+e(f.k)+'/"><span class="fv-s" aria-hidden="true">★</span><b>'+e(f.t)+'</b></a>'}).join("")+'</div>';s.hidden=false}catch(x){}})(${JSON.stringify(root)},${JSON.stringify(sw)})</script>`;
function rootHome(racine=false){
  /* racine : copie de l'accueil publiée à l'adresse principale du compte, pour que Google y lise le nom et l'icône du site */
  const ROOT=new URL(SITE.url).origin+"/",home=racine?ROOT:SITE.url;
  const LIVE=CTX.filter(c=>c.sw.disponible===true);
  const dispo=LIVE.map(c=>c.sw.nom),liste=dispo.length>1?dispo.slice(0,-1).join(", ")+" et "+dispo.at(-1):dispo[0];
  const title=racine?`${SITE.nom} : leçons animées gratuites pour ${liste}`:`${SITE.nom} : ${liste} en leçons animées`;
  const desc=cutDesc(`Leçons animées et gratuites pour apprendre ${liste} pas à pas : formules, mise en forme, raccourcis, parcours guidés, exercices.`);
  const ld={"@context":"https://schema.org","@type":"WebSite",name:SITE.nom,alternateName:["Clic-par-clic","Clic par clic, leçons animées"],url:home,inLanguage:"fr",description:desc,publisher:{"@type":"Organization",name:SITE.nom,url:SITE.url,logo:`${SITE.url}assets/favicon-192.png`}};
  const verif=SITE.verificationGoogle?`<meta name="google-site-verification" content="${SITE.verificationGoogle}">\n`:"";
  const softs=SOFTS.map(sw=>{const c=LIVE.find(x=>x.sw===sw);
    const inner=`<span class="ico" aria-hidden="true"><svg viewBox="0 0 24 24">${sw.icone}</svg></span><span class="sb"><b>${esc(sw.nom)}</b><span class="sd">${esc(sw.accroche)}</span><small>${c?`${c.lessons.length} leçons${c.parcours.length?` · ${c.parcours.length} parcours guidé${c.parcours.length>1?"s":""}`:""}`:"Bientôt disponible"}</small></span>`;
    return c?`<a class="soft" href="${sw.id}/" data-sw="${sw.id}" data-ids="${c.lessons.map(l=>l.id).join(" ")}" style="--k:var(--${sw.couleur})">${inner}<span class="tp" aria-hidden="true"><i></i></span></a>`
            :`<div class="soft soon" aria-disabled="true" style="--k:var(--${sw.couleur})">${inner}</div>`;}).join("\n");
  const gcards=GLOSSAIRE.map(g=>`<a class="card" hidden href="glossaire/${g.id}/" data-id="glossaire-${g.id}" data-sw="glossaire" data-s="${esc(norm(`${g.mot} ${g.court} ${g.motsCles} glossaire définition`))}"><span class="cn">${esc(g.mot)}</span><span class="cd">${esc(g.court)}</span><span class="cf"><span class="swt">Glossaire · ${esc(SWN[g.logiciel])}</span><span>Définition</span></span></a>`).join("\n");
  const results=LIVE.map(({sw,lessons})=>lessons.map(l=>`<a class="card" hidden href="${sw.id}/${l.id}/" data-id="${l.id}" data-sw="${sw.id}" data-s="${esc(norm(`${sw.nom} ${l.titre} ${l.resume} ${l.motsCles||""} ${l.cat.nom} ${(l.en||[]).map(f=>f.en).join(" ")}`))}"><span class="cn">${esc(l.titre)}</span><span class="cd">${esc(l.resume)}</span><span class="cf"><span class="swt" style="--k:var(--${sw.couleur})">${esc(sw.nom)} · ${esc(l.cat.nom)}</span><span>${l.etapes.length} étapes</span></span></a>`).join("\n")).join("\n");
  const A=fs.existsSync("content/accueil.json")?readJson("content/accueil.json"):{};
  const findL=id=>{const l=ALL.find(x=>x.id===id);if(!l)throw new Error(`accueil.json : leçon « ${id} » introuvable`);return l;};
  const featP=(A.parcours||[]).map(k=>{const[sid,pid]=k.split("/"),c=CTX.find(x=>x.sw.id===sid),p=c&&c.parcours.find(x=>x.id===pid);if(!p)throw new Error(`accueil.json : parcours « ${k} » introuvable`);return[c.sw,p];});
  const featL=(A.lecons||[]).map(findL),featC=(A.cas||[]).map(findL);
  const CICO='<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M9 7V5a2 2 0 0 1 2-2h2a2 2 0 0 1 2 2v2M3 13h18"/>';
  const routeCard=(sw,p)=>`<a class="route" href="${sw.id}/parcours/${p.id}/" data-ids="${p.lecons.join(" ")}" style="--k:var(--${p.couleur})"><span class="rh"><span class="ico" aria-hidden="true"><svg viewBox="0 0 24 24">${PICO}</svg></span><span><b>${esc(p.titre)}</b><small>${esc(sw.nom)} · ${esc(p.pour)}</small></span></span><span class="rd">${esc(p.resume)}</span><span class="rf"><span class="rn">${p.items.length} leçons</span><span class="tp"><i></i></span></span></a>`;
  const lessonCard=l=>`<a class="card" href="${l.sw.id}/${l.id}/" data-id="${l.id}"><span class="cn">${esc(l.titre)}</span><span class="cd">${esc(l.resume)}</span><span class="cf"><span class="swt" style="--k:var(--${l.sw.couleur})">${esc(l.sw.nom)} · ${esc(l.cat.nom)}</span><span>${l.etapes.length} étapes</span></span></a>`;
  const caseCard=l=>`<a class="route case" href="${l.sw.id}/${l.id}/" data-ids="${l.id}" style="--k:var(--${l.cat.couleur})"><span class="rh"><span class="ico" aria-hidden="true"><svg viewBox="0 0 24 24">${CICO}</svg></span><span><b>${esc((t=>t[0].toUpperCase()+t.slice(1))(l.titre.replace(/^Cas pratique : /,"")))}</b><small>${esc(l.sw.nom)} · cas pratique en ${l.etapes.length} étapes</small></span></span><span class="rd">${esc(l.resume)}</span><span class="rf"><span class="rn">${l.hasFile?"Avec fichier Excel à télécharger":"Cas pratique"}</span><span class="tp"><i></i></span></span></a>`;
  const feat=`${featP.length?`<section class="feat"><h2 class="lbl">Parcours guidés</h2><div class="rgrid">\n${featP.map(([sw,p])=>routeCard(sw,p)).join("\n")}\n</div></section>`:""}
    ${featL.length?`<section class="feat"><h2 class="lbl">Les leçons les plus consultées</h2><div class="cards">\n${featL.map(lessonCard).join("\n")}\n</div></section>`:""}
    ${featC.length?`<section class="feat"><h2 class="lbl">Cas pratiques</h2><div class="rgrid">\n${featC.map(caseCard).join("\n")}\n</div></section>`:""}`;
  const themes={};LIVE.forEach(({sw,cats})=>cats.forEach(c=>{if(!themes[c.id])themes[c.id]=sw.id;}));
  return head({title,desc,url:home,root:"",ld,extra:(racine?`<base href="${SITE.url}">\n`:"")+verif})+`  <main id="root">
    <header class="hero hdemo-wrap"><div class="htxt">
      <h1>Vos logiciels, <em>clic par clic.</em></h1>
      <p>Des leçons animées et gratuites : on voit le geste, puis on le refait. Excel, Word, PowerPoint et les bases de l'ordinateur.</p>
      <div class="tools"><input id="q" type="search" placeholder="Rechercher : sommaire Word, RECHERCHEV, faire un PDF…" aria-label="Rechercher une leçon"></div>
    </div>${DEMO}</header>
    <a class="resume" id="resume" href="${LIVE[0].sw.id}/" hidden><span><small>Continuer</small><b></b></span><span aria-hidden="true">→</span></a>
    ${favBlock("",null)}
    <section id="softs"><h2 class="lbl">Choisir un logiciel</h2><div class="sgrid">
${softs}
    </div></section>
    <div id="feats">
    ${modTile("",null)}
    ${toolsTile()}
    ${askLine("accueil")}
    ${feat}
    ${(()=>{const Q=qList();if(!Q.length)return"";const pick=["informatique","word","excel","powerpoint"].map(s=>Q.find(q=>q.logiciel===s)).filter(Boolean);
      return`<section class="feat"><h2 class="lbl">Questions fréquentes</h2><div class="also-l">${pick.map(q=>`<a href="questions/${q.id}/"><b>${esc(q.question)}</b><small>${esc(cutDesc(q.reponse))}</small></a>`).join("")}</div><p class="qall"><a href="questions/">Toutes les questions fréquentes →</a></p></section>`;})()}
    </div>
    <section id="results" hidden><div class="cards">
${gcards}
${results}
    </div><p class="empty" id="none" hidden>Aucune leçon ne correspond à votre recherche. ${askLink("accueil","Demandez-la",true)}</p></section>
  </main>
</div>
<script type="application/json" id="themes">${JSON.stringify(themes)}</script>
<script src="assets/app.js"></script>
<script src="assets/root.js"></script>
</body>
</html>
`;}

/* ---------- page d'une leçon ---------- */
function cutDesc(t){if(t.length<=158)return t;const c=t.slice(0,158),i=Math.max(c.lastIndexOf(". "),c.lastIndexOf(" : "));return i>80?t.slice(0,i+1).replace(/ :$/,"."):c.slice(0,c.lastIndexOf(" "))+"…";}
/* hauteur réservée pour la grille Excel (évite que la page saute au chargement) : même règle que dims() de player.js, en estimation */
function sheetRows(l){if(!l.grille)return"";const s=JSON.stringify((l.etapes||[]).map(({t,...x})=>x))+JSON.stringify(l.graphique||"");
  let R=l.grille.length;for(const m of s.matchAll(/\$?\b[A-Z]{1,2}\$?(\d{1,3})\b/g))R=Math.max(R,+m[1]);
  const d=Math.max(R+1,7),m=l.graphique?Math.max(l.grille.length+9,d):d;
  return ` style="--rows-d:${d};--rows-m:${m}"`;}
function lessonPage(l,i,{sw,lessons,parcours:PARCOURS}){
  const c=l.cat,prev=lessons[i-1],next=lessons[i+1],url=`${SITE.url}${sw.id}/${l.id}/`,hub=`${SITE.url}${sw.id}/`;
  const title=l.titreSeo?`${l.titreSeo} | ${SITE.nom}`:`${l.titre} – ${sw.nom} en animation | ${SITE.nom}`;
  const gd=l.guide;
  const desc=gd?cutDesc(gd.intro):`${l.resume} Leçon ${sw.nom} animée en ${l.etapes.length} étapes, niveau ${LV[l.niveau].toLowerCase()}, gratuite.`;
  const crumbs={"@context":"https://schema.org","@type":"BreadcrumbList",itemListElement:[
    {"@type":"ListItem",position:1,name:SITE.nom,item:SITE.url},
    {"@type":"ListItem",position:2,name:sw.nom,item:hub},
    {"@type":"ListItem",position:3,name:c.nom,item:`${hub}#theme-${c.id}`},
    {"@type":"ListItem",position:4,name:l.titre,item:url}]};
  const voir=(l.voirAussi||[]).map(id=>{const x=lessons.find(y=>y.id===id);if(!x)throw new Error(`${l.id} : voirAussi « ${id} » introuvable`);return x;});
  if(!voir.length)lessons.filter(x=>x.cat===c&&x!==l).slice(0,3).forEach(x=>voir.push(x));
  const me=`${sw.id}/${l.id}`,ail=LIENS.filter(p=>p.includes(me)).map(p=>p.find(k=>k!==me)).map(k=>{const[s,id]=k.split("/"),x=ALL.find(y=>y.sw.id===s&&y.id===id);if(!x)throw new Error(`liens-logiciels : « ${k} » introuvable`);return x;}).filter(x=>x.sw.disponible===true);
  const guide=gd?`
    <section class="guide">
      <h2>${esc(gd.question||`À quoi sert ${l.titre} ?`)}</h2>
      <p>${esc(gd.intro)}</p>
      <h3>${esc(gd.exemple.titre||"Exemple")}</h3>
      <p><code class="gx">${esc(gd.exemple.formule)}</code></p>
      <p>${esc(gd.exemple.explication)}</p>
      <h3>Erreurs fréquentes</h3>
      <ul>${gd.erreurs.map(([a,b])=>`<li><b>${esc(a)}</b>${esc(b)}</li>`).join("")}</ul>
      <h3>Questions fréquentes</h3>
      ${gd.faq.map(([q,r])=>`<h4>${esc(q)}</h4><p>${esc(r)}</p>`).join("")}
    </section>`:"";
  const gl=GLOSSAIRE.filter(g=>g.lecons.includes(`${sw.id}/${l.id}`));
  const glos=gl.length?`
    <p class="glink">Glossaire : ${gl.map(g=>`<a href="../../glossaire/${g.id}/">${esc(g.mot)}</a>`).join(" · ")}</p>`:"";
  const also=voir.length?`
    <section class="also"><h2>Voir aussi</h2><div class="also-l">${voir.map(x=>`<a href="../${x.id}/"><b>${esc(x.titre)}</b><small>${esc(x.resume)}</small></a>`).join("")}${ail.map(x=>`<a href="../../${x.sw.id}/${x.id}/"><b>${esc(x.titre)}</b><small>Dans ${esc(x.sw.nom)} · ${esc(x.resume)}</small></a>`).join("")}</div></section>`:"";
  const ld={"@context":"https://schema.org","@type":"LearningResource",name:`${l.titre} dans ${sw.nom}`,description:l.resume,inLanguage:"fr",isAccessibleForFree:true,educationalLevel:LV[l.niveau],learningResourceType:"Leçon animée",url,isPartOf:{"@type":"Course",name:`${SITE.nom} : apprendre ${sw.nom} en animation`,url:hub}};
  const lec=l.lecteur||sw.lecteur,isWord=lec!=="player.js",isPpt=lec==="player-ppt.js";
  const data=isWord?{id:l.id,doc:l.document,s:l.etapes}:{id:l.id,g:l.grille,s:l.etapes};
  const inP=PARCOURS.filter(p=>p.lecons.includes(l.id)).map(p=>({id:p.id,t:p.titre,l:p.items.map(x=>[x.id,x.titre])}));
  if(inP.length)data.parcours=inP;
  if(l.ruban)data.rib=1;if(l.sansEnTete)data.nh=1;if(l.largeurs)data.w=l.largeurs;if(l.graphique)data.chart=l.graphique;
  return head({title,desc,url,root:"../../",ld,extra:`<script type="application/ld+json">${JSON.stringify(crumbs).replace(/</g,"\\u003c")}</script>\n`,noindex:sw.disponible!==true})+`  <main id="lesson">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><a href="../#theme-${c.id}">${esc(c.nom)}</a><span aria-hidden="true">›</span><span>${esc(l.titre)}</span></nav>
    <a class="sr-only sr-focus" href="#etapes-texte" data-open-text>Lire cette leçon en version texte</a>
    <div class="lhead">
      <div class="meta"><span class="tag" style="--k:var(--${c.couleur})">${ico(c)}${esc(c.nom)}</span><span>${bars(l.niveau)} ${LV[l.niveau]}</span><button class="fav" type="button" data-fav="${sw.id}/${l.id}" data-t="${esc(l.titre)}" data-sw="${sw.id}" aria-pressed="false"><span class="fv-i" aria-hidden="true">☆</span><span class="fv-t">Garder dans Mes leçons</span></button></div>
      <h1>${esc(l.titre)}</h1>
      <p>${esc(l.resume)}</p>
      ${l.en&&l.en.length?`<p class="enl">En anglais : ${l.en.map(f=>`<b lang="en">${esc(f.en)}</b>`).join(", ")} · <a href="../fonctions-francais-anglais/">Toutes les fonctions en anglais</a> · <a href="../${TRAD_ID}/">Traduire une formule</a></p>`:""}
    </div>
    ${isWord?`<div class="win wword${isPpt?" wppt":lec==="player-pc.js"?" wpc":""}">
      <div id="ribwrap" style="min-height:103px"><div class="ribbon" id="ribbon"></div><div class="ribpanel" id="ribpanel" tabindex="0" aria-label="Ruban" hidden></div></div>
      <div class="wstage"><aside class="wnav" id="wnav" tabindex="0" aria-label="Volet de gauche" hidden></aside><div class="wdoc" id="wdoc" tabindex="0" aria-label="Document"></div><div class="keys" id="keys" hidden></div></div>
      <div class="wstatus" id="wstatus"></div><div class="cursor" id="wcursor"><svg viewBox="0 0 20 24"><path d="M2 1.5v17l4.6-4.2 3 7 2.9-1.2-3-6.9h6.3z"/></svg></div>`:`<div class="win${l.etapes.some(e=>e.pivot)?" haspv":""}">
      <div id="ribwrap" style="min-height:${l.ruban?103:35}px"><div class="ribbon" id="ribbon"></div><div class="ribpanel" id="ribpanel" tabindex="0" aria-label="Ruban" hidden></div></div>
      <div class="fbar"><div class="namebox" id="namebox"></div><div class="fx">fx</div><div class="formula" id="formula"></div></div>
      <div class="stage"><div class="sheetwrap" id="sheetwrap"${sheetRows(l)} tabindex="0" role="region" aria-label="Feuille de calcul de la leçon"><div class="sheetinner"><table class="sheet" id="sheet"></table><div class="ov" id="ov"></div></div></div><aside class="pivot" id="pivot" hidden></aside><div class="keys" id="keys" hidden></div><div class="msg" id="msg" hidden></div><div class="preview" id="preview" hidden></div></div>
      <div class="tabs" id="tabs"></div>`}
      <p class="cap" id="text" aria-live="polite">${l.etapes[0].t}</p>
      <div class="bar">
        <button class="ic" id="prev" aria-label="Étape précédente"><svg viewBox="0 0 16 16"><path d="M10.5 2 4 8l6.5 6 1.2-1.3L6.6 8l5.1-4.7z"/></svg></button>
        <button class="ic play" id="play" aria-label="Lecture"></button>
        <button class="ic" id="next" aria-label="Étape suivante"><svg viewBox="0 0 16 16"><path d="M5.5 2 12 8l-6.5 6-1.2-1.3L9.4 8 4.3 3.3z"/></svg></button>
        <button class="ic speed" id="speed" type="button" aria-label="Vitesse normale : cliquer pour changer">1×</button>
        <button class="ic voice" id="voice" aria-label="Lire les étapes à voix haute" aria-pressed="false" title="Lecture à voix haute" hidden></button>
        <div class="progress" id="progress"></div>
        <span class="count" id="count"></span>
      </div>
    </div>
    ${(l.exos||[]).map(x=>`<a class="xlink" href="../${x.id}/"><span class="xlk-i" aria-hidden="true">✎</span><span><small>Entraînez-vous</small><b>Exercice : ${esc(x.titre)}</b></span><span aria-hidden="true">→</span></a>`).join("")}
    <div class="sharebox" id="sharebox"><span class="avis" id="avis" aria-live="polite"><span class="aq">Cette leçon vous a aidé ?</span><button type="button" data-avis="oui">Oui</button><button type="button" data-avis="non">Non</button></span><button class="share-btn" type="button" data-share>Partager la leçon</button></div>
    <p class="hint">Clavier : <kbd>←</kbd> <kbd>→</kbd> pour changer d'étape, <kbd>Espace</kbd> pour lancer ou mettre en pause.</p>
    ${l.hasFile?`<a class="dl" href="../../fichiers/${sw.id}/${l.id}.xlsx" download="${l.id}.xlsx"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg><span><b>Télécharger le fichier d'exercice</b><small>Excel · consignes, données de départ et solution</small></span></a>`:""}<div class="pband" id="pband" hidden></div>
    <details class="sx"><summary>Syntaxe <code>${esc(l.syntaxe)}</code></summary><dl>${l.arguments.map(([a,b])=>`<dt>${esc(a)}</dt><dd>${esc(b)}</dd>`).join("")}</dl></details>
    <details class="sx" id="etapes-texte"><summary>Toutes les étapes en texte</summary><ol class="steps">${l.etapes.map(s=>`<li>${s.t}</li>`).join("")}</ol></details>${guide}${glos}${also}
    <nav class="lnav" aria-label="Leçons voisines">${prev?`<a href="../${prev.id}/"><small>← Précédente</small>${esc(prev.titre)}</a>`:""}${next?`<a class="nx" id="nextLesson" href="../${next.id}/"><small>Suivante →</small>${esc(next.titre)}</a>`:""}</nav>
  </main>
</div>
<script type="application/json" id="lesson-data">${JSON.stringify(data).replace(/</g,"\\u003c")}</script>
<script src="../../assets/app.js"></script>
<script src="../../assets/${lec}"></script>
</body>
</html>
`;}

/* ---------- page d'un parcours ---------- */
/* ---------- exercices interactifs ---------- */
const EXOS={};
function exoTable(x){const w=Math.max(...x.grille.map(r=>r.length)),cols=[...Array(w)].map((_,i)=>String.fromCharCode(65+i));
  const all=[x.cible,...(x.recopie||[])];
  return `<table class="xsheet"><thead><tr><th><span class="sr-only">Coin</span></th>${cols.map(c=>`<th>${c}</th>`).join("")}</tr></thead><tbody>${x.grille.map((r,ri)=>`<tr><th>${ri+1}</th>${cols.map((c,ci)=>{const k=c+(ri+1),v=r[ci]??"",num=/^-?[\d\s\u00a0,]+(€|%)?$/.test(String(v).trim())&&v!=="";
    return `<td data-k="${k}" class="${[num?"xn":"",k===x.cible?"xtarget":"",all.indexOf(k)>0?"xrec":"",ri===0?"xhead":""].join(" ").trim()}">${k===x.cible?"?":esc(v)}</td>`;}).join("")}</tr>`).join("")}</tbody></table>`;}
function exercisePage(x,i,list,{sw}){
  const url=`${SITE.url}${sw.id}/${x.id}/`,next=list[i+1];
  const title=`Exercice ${sw.nom} corrigé – ${x.titre} | ${SITE.nom}`;
  const desc=cutDesc(`${x.consigne} Exercice interactif gratuit, corrigé par le site.`);
  const ld={"@context":"https://schema.org","@type":"LearningResource",name:`Exercice : ${x.titre}`,description:x.resume,inLanguage:"fr",isAccessibleForFree:true,learningResourceType:"Exercice interactif",url,educationalLevel:"Débutant",teaches:x.l.titre};
  const keys=["=",";","$",":","(",")","\"","*","/","+","-",">","<","⌫"];
  return head({title,desc,url,root:"../../",ld,noindex:sw.disponible!==true})+`  <main class="xpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><a href="../exercices/">Exercices</a><span aria-hidden="true">›</span><span>${esc(x.titre)}</span></nav>
    <div class="lhead"><div class="meta"><span class="tag">✎ Exercice ${i+1} sur ${list.length}</span></div><h1>${esc(x.titre)}</h1></div>
    <p class="xcons">${esc(x.consigne)}</p>
    <div class="xwin">
      <div class="xbar"><span class="xname">${x.cible}</span><span class="xfx">fx</span><input id="xin" type="text" inputmode="text" autocomplete="off" autocapitalize="characters" spellcheck="false" aria-label="Votre formule" placeholder="Tapez votre formule, puis Entrée"></div>
      <div class="xkeys">${keys.map(k=>`<button type="button" data-k="${esc(k)}" aria-label="${k==="⌫"?"Effacer":"Insérer "+esc(k)}">${esc(k)}</button>`).join("")}</div>
      <div class="xsheetwrap">${exoTable(x)}</div>
    </div>
    <p class="xtip">Astuce : cliquez sur une cellule pour l'insérer dans la formule, ou faites glisser sur une plage. Sur téléphone, touchez une cellule, tapez « : », puis touchez la dernière cellule de la plage.</p>
    <div class="xact"><button type="button" id="xok" class="share-btn">Valider</button><button type="button" id="xhint" class="xbtn">Indice</button><button type="button" id="xsol" class="xbtn" hidden>Voir la solution</button></div>
    <div id="xmsg" class="xmsg" role="status" aria-live="polite"></div>
    <div id="xnext" class="xnextw" hidden>${next?`<a class="resume" href="../${next.id}/"><span><small>Exercice suivant</small><b>${esc(next.titre)}</b></span><span aria-hidden="true">→</span></a>`:`<a class="resume" href="../exercices/"><span><small>Dernier exercice</small><b>Revenir à la liste des exercices</b></span><span aria-hidden="true">→</span></a>`}</div>
    <details class="sx" id="xcorr"><summary>Corrigé</summary><p><code class="gx">${esc(x.solution)}</code></p><p>${esc(x.explication)}</p></details>
    <a class="xlink" href="../${x.l.id}/"><span class="xlk-i" aria-hidden="true">▶</span><span><small>Besoin d'aide ?</small><b>Revoir la leçon animée : ${esc(x.l.titre)}</b></span><span aria-hidden="true">→</span></a>
  </main>
</div>
<script type="application/json" id="ex-data">${JSON.stringify({id:x.id,titre:x.titre,grille:x.grille,cible:x.cible,recopie:x.recopie||[],solution:x.solution,format:x.format||"",indice:x.indice,bravo:x.bravo,fonction:x.fonction,dollar:!!x.dollar,exige:x.exige,exigeMsg:x.exigeMsg}).replace(/</g,"\\u003c")}</script>
<script src="../../assets/app.js"></script>
<script src="../../assets/exercices.js"></script>
</body>
</html>
`;}
function exercisesIndex(list,{sw}){
  const url=`${SITE.url}${sw.id}/exercices/`;
  const title=`Exercices ${sw.nom} corrigés et interactifs | ${SITE.nom}`;
  const desc=`Des exercices ${sw.nom} gratuits et interactifs : tapez la formule, le site la corrige et vous aide. SOMME, MOYENNE, SI, NB.SI, RECHERCHEV…`;
  const ld={"@context":"https://schema.org","@type":"ItemList",name:`Exercices ${sw.nom}`,url,itemListElement:list.map((x,i)=>({"@type":"ListItem",position:i+1,url:`${SITE.url}${sw.id}/${x.id}/`,name:x.titre}))};
  return head({title,desc,url,root:"../../",ld,noindex:sw.disponible!==true})+`  <main class="xpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><span>Exercices</span></nav>
    <div class="lhead"><h1>S'entraîner sur ${esc(sw.nom)}</h1><p>Tapez vous-même la formule : le site la calcule, vous dit si elle est juste et vous aide si besoin. Aucun compte n'est nécessaire.</p></div>
    <ol class="rlist xlist">
${list.map((x,i)=>`<li data-id="${x.id}"><a href="../${x.id}/"><span class="rnum">${i+1}</span><span class="rt"><b>${esc(x.titre)}</b><small>${esc(x.resume)}</small></span><span class="xdone" aria-hidden="true"></span></a></li>`).join("\n")}
    </ol>
  </main>
</div>
<script src="../../assets/app.js"></script>
<script>try{const d=JSON.parse(localStorage.getItem("cpc-ex")||"[]");document.querySelectorAll(".xlist li").forEach(li=>{if(d.includes(li.dataset.id))li.classList.add("done");});}catch(e){}</script>
</body>
</html>
`;}
const GLOS={};
function glossaryPage(list,{sw}){
  const url=`${SITE.url}${sw.id}/fonctions-francais-anglais/`;
  const title=`Fonctions ${sw.nom} en français et en anglais | ${SITE.nom}`;
  const desc=`Traduction de ${list.length} fonctions ${sw.nom} du français vers l'anglais et inversement : RECHERCHEV = VLOOKUP, SI = IF, SOMME = SUM, NB.SI = COUNTIF…`;
  const groups=[...new Set(list.map(f=>f.groupe))];
  const ld={"@context":"https://schema.org","@type":"DefinedTermSet",name:`Fonctions ${sw.nom} : français et anglais`,url,hasDefinedTerm:list.map(f=>({"@type":"DefinedTerm",name:f.fr,alternateName:f.en,description:f.desc}))};
  return head({title,desc,url,root:"../../",ld,noindex:sw.disponible!==true})+`  <main class="glos">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><span>Fonctions en anglais</span></nav>
    <div class="lhead"><h1>Fonctions ${esc(sw.nom)} : français ↔ anglais</h1><p>Un tutoriel en anglais parle de VLOOKUP ou de IF ? Voici le nom de chaque fonction dans les deux langues. Dans ${esc(sw.nom)} en français, tapez toujours le nom français, avec des ; entre les arguments.</p></div>
    <a class="xhub" href="../${TRAD_ID}/"><span class="xlk-i" aria-hidden="true">⇄</span><span><small>Outil gratuit</small><b>Traduire une formule entière, séparateurs compris</b></span><span aria-hidden="true">→</span></a>
    <div class="tools"><input id="gq" type="search" placeholder="Chercher en français ou en anglais : vlookup, somme, countif…" aria-label="Chercher une fonction"></div>
${groups.map(g=>`    <section class="gsec"><h2>${esc(g)}</h2><table class="gtab"><thead><tr><th>Français</th><th>Anglais</th><th>À quoi ça sert</th></tr></thead><tbody>
${list.filter(f=>f.groupe===g).map(f=>`<tr data-s="${esc(norm(f.fr+" "+f.en+" "+f.desc))}"><td><b>${esc(f.fr)}</b></td><td lang="en">${esc(f.en)}</td><td>${esc(f.desc)}${f.l?` <a href="../${f.l.id}/">Voir la leçon</a>`:""}</td></tr>`).join("\n")}
</tbody></table></section>`).join("\n")}
    <p class="gnone" id="gnone" hidden>Aucune fonction ne correspond.</p>
  </main>
</div>
<script src="../../assets/app.js"></script>
<script>(function(){const q=document.getElementById("gq"),n=s=>s.toLowerCase().normalize("NFD").replace(/[\\u0300-\\u036f]/g,"");
q.addEventListener("input",()=>{const v=n(q.value.trim());let any=0;document.querySelectorAll(".gsec").forEach(sec=>{let k=0;sec.querySelectorAll("tbody tr").forEach(tr=>{const ok=!v||tr.dataset.s.includes(v);tr.hidden=!ok;if(ok)k++;});sec.hidden=!k;any+=k;});document.getElementById("gnone").hidden=!!any;});})();</script>
</body>
</html>
`;}
/* ---------- traducteur de formules anglais ↔ français ---------- */
function tradPairs(ctx){
  const extra=readJson(`content/${ctx.sw.id}/traduction.json`).fonctions;
  const seen=new Set(),out=[];
  for(const f of ctx.fonctions){if(!seen.has(f.fr)){seen.add(f.fr);out.push([f.fr,f.en,f.l?f.l.id:null]);}}
  for(const [fr,en] of extra){if(seen.has(fr))throw new Error(`traduction.json : « ${fr} » est déjà dans fonctions.json`);seen.add(fr);out.push([fr,en,null]);}
  return out;}
const TRAD_EX=[
  ["Chercher un prix","=VLOOKUP(A2,Products!A:C,3,FALSE)"],
  ["Admis ou non","=IF(B2>=10,\"Pass\",\"Fail\")"],
  ["Somme selon deux critères","=SUMIFS(C:C,A:A,\"North\",B:B,\">100\")"],
  ["Recherche avec message","=IFERROR(XLOOKUP(E2,A:A,B:B),\"Not found\")"],
  ["Prix TTC arrondi","=ROUND(B2*1.2,2)"],
  ["Date en texte","=TEXT(A2,\"dd/mm/yyyy\")"],
  ["Compter sur une autre feuille","=COUNTIF(Sheet1!B2:B50,\"Yes\")"],
  ["INDEX et EQUIV","=INDEX(B2:B20,MATCH(E2,A2:A20,0))"]];
function tradPage(ctx){const{sw}=ctx;
  const pairs=tradPairs(ctx);
  const sb={window:{CPC_TRAD:{pairs}},document:{getElementById:()=>null,querySelectorAll:()=>[]}};
  vm.runInNewContext(fs.readFileSync("src/traducteur.js","utf8"),sb);
  const tr=sb.window.cpcTraduire;
  const ex=TRAD_EX.map(([t,en])=>({t,en,fr:tr(en,"en").out}));
  const url=`${SITE.url}${sw.id}/${TRAD_ID}/`;
  const title=`Traduire une formule Excel de l'anglais au français | ${SITE.nom}`;
  const desc=`Collez une formule Excel en anglais : elle est traduite en français (VLOOKUP → RECHERCHEV, virgules → points-virgules, TRUE → VRAI). Et inversement. Gratuit.`;
  const faq=[
    ["Pourquoi Excel affiche #NOM? quand je colle une formule anglaise ?","Excel en français ne reconnaît pas les noms anglais comme VLOOKUP ou IF. Traduisez la formule ici, puis collez la version française."],
    ["Un classeur créé en anglais s'ouvre-t-il correctement en français ?","Oui. Les formules enregistrées dans un fichier sont traduites automatiquement à l'ouverture. Seul le texte copié depuis un tutoriel, un forum ou une IA doit être traduit."],
    ["Pourquoi le point-virgule à la place de la virgule ?","En français, la virgule sert déjà de séparateur décimal (1,5). Excel utilise donc le point-virgule pour séparer les arguments d'une fonction."],
    ["Ma formule est-elle envoyée quelque part ?","Non. La traduction se fait entièrement dans votre navigateur ; rien n'est enregistré ni transmis."]];
  const ld={"@context":"https://schema.org","@graph":[
    {"@type":"WebApplication",name:"Traducteur de formules Excel anglais ↔ français",url,applicationCategory:"UtilitiesApplication",operatingSystem:"Tous",inLanguage:"fr",isAccessibleForFree:true,offers:{"@type":"Offer",price:"0",priceCurrency:"EUR"},description:desc},
    {"@type":"FAQPage",mainEntity:faq.map(([q,a])=>({"@type":"Question",name:q,acceptedAnswer:{"@type":"Answer",text:a}}))}]};
  const diffs=[["Nom des fonctions","VLOOKUP, IF, SUMIFS","RECHERCHEV, SI, SOMME.SI.ENS"],["Séparateur des arguments","virgule  ,","point-virgule  ;"],["Nombre décimal","1.5","1,5"],["Valeurs logiques","TRUE, FALSE","VRAI, FAUX"],["Erreurs","#VALUE!  #NAME?  #NUM!","#VALEUR!  #NOM?  #NOMBRE!"],["Feuille par défaut","Sheet1!A1","Feuil1!A1"],["Format de date de TEXT","\"dd/mm/yyyy\"","\"jj/mm/aaaa\""]];
  return head({title,desc,url,root:"../../",ld,noindex:sw.disponible!==true})+`  <main class="glos trad">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><span>Traduire une formule</span></nav>
    <div class="lhead"><h1>Traduire une formule ${esc(sw.nom)} anglais ↔ français</h1><p>Collez la formule trouvée dans un tutoriel : la version à taper dans votre ${esc(sw.nom)} s'affiche aussitôt.</p></div>
    <section class="tbox" aria-label="Traducteur">
      <div class="chips" role="group" aria-label="Sens de la traduction"><button class="chip" type="button" data-sens="en" aria-pressed="true">Anglais → français</button><button class="chip" type="button" data-sens="fr" aria-pressed="false">Français → anglais</button></div>
      <label class="tl" for="tsrc">Formule à traduire</label>
      <textarea id="tsrc" rows="3" spellcheck="false" autocomplete="off" placeholder="=VLOOKUP(A2,Products!A:C,3,FALSE)"></textarea>
      <div class="tl" id="tlab">Formule en français</div>
      <div class="tres"><output id="tout" for="tsrc" aria-live="polite"></output><button type="button" class="share-btn" id="tcopy" disabled>Copier</button></div>
      <div id="tinfo" class="tinfo"></div>
    </section>
    <section class="gsec"><h2>Exemples courants</h2><p class="tsub">Cliquez sur un exemple pour l'essayer.</p><table class="gtab tex"><thead><tr><th>Anglais</th><th>Français</th><th>Usage</th></tr></thead><tbody>
${ex.map(e=>`<tr><td lang="en"><button type="button" class="texb" data-ex="${esc(e.en)}">${esc(e.en)}</button></td><td>${esc(e.fr)}</td><td>${esc(e.t)}</td></tr>`).join("\n")}
</tbody></table></section>
    <section class="gsec"><h2>Ce qui change d'une langue à l'autre</h2><table class="gtab tdiff"><thead><tr><th>Élément</th><th>Anglais</th><th>Français</th></tr></thead><tbody>
${diffs.map(([a,b,c])=>`<tr><td>${esc(a)}</td><td lang="en">${esc(b)}</td><td>${esc(c)}</td></tr>`).join("\n")}
</tbody></table></section>
    <section class="gsec"><h2>Questions fréquentes</h2>
${faq.map(([q,a])=>`<h3 class="tq">${esc(q)}</h3><p class="tsub">${esc(a)}</p>`).join("\n")}
    </section>
    <a class="xhub" href="../fonctions-francais-anglais/"><span class="xlk-i" aria-hidden="true">⇄</span><span><small>Liste complète</small><b>Toutes les fonctions ${esc(sw.nom)} en français et en anglais</b></span><span aria-hidden="true">→</span></a>
  </main>
</div>
<script src="../../assets/app.js"></script>
<script>window.CPC_TRAD=${JSON.stringify({pairs}).replace(/</g,"\\u003c")};</script>
<script src="../../assets/traducteur.js"></script>
</body>
</html>
`;}
function besoinPage(ctx){const{sw,besoins}=ctx;
  const url=`${SITE.url}${sw.id}/${BESOIN_ID}/`,n=besoins.reduce((a,g)=>a+g.items.length,0);
  const title=`Quelle fonction Excel utiliser ? Trouvez la bonne formule | ${SITE.nom}`;
  const desc=`Compter avec une condition, chercher une valeur, calculer un âge, gérer #N/A… Choisissez votre besoin : la fonction Excel, un exemple et la leçon animée.`;
  const faq=[["Comment trouver la fonction Excel dont j'ai besoin ?","Partez de ce que vous voulez obtenir (compter, additionner, chercher, comparer…), puis choisissez la phrase la plus proche dans la liste : la fonction, un exemple de formule et la leçon s'affichent."],
    ["Les formules sont-elles en français ?","Oui, comme dans Excel en français : noms de fonctions en français et point-virgule entre les arguments. Pour une formule trouvée en anglais, utilisez le traducteur de formules."],
    ["RECHERCHEX ou RECHERCHEV ?","RECHERCHEX est plus simple et plus souple, disponible dans Microsoft 365 et Excel 2021. RECHERCHEV reste utile pour les anciennes versions."]];
  const ld={"@context":"https://schema.org","@graph":[
    {"@type":"WebApplication",name:"Quelle fonction Excel utiliser ?",url,applicationCategory:"EducationalApplication",operatingSystem:"Tous",inLanguage:"fr",isAccessibleForFree:true,offers:{"@type":"Offer",price:"0",priceCurrency:"EUR"},description:desc},
    {"@type":"FAQPage",mainEntity:faq.map(([q,a])=>({"@type":"Question",name:q,acceptedAnswer:{"@type":"Answer",text:a}}))}]};
  const card=it=>{const[b,f,fx,ex,,mc]=it;return`<li class="qfc" data-s="${esc(norm(b+" "+f+" "+ex+" "+(mc||"")+" "+it.l.titre))}"><h3>${esc(b)}</h3><p class="qff">${esc(f)}</p><code class="qfx">${esc(fx)}</code><p class="qfe">${esc(ex)}</p><a href="../${it.l.id}/">Voir la leçon : ${esc(it.l.titre)} <span aria-hidden="true">→</span></a></li>`;};
  return head({title,desc,url,root:"../../",ld,noindex:sw.disponible!==true})+`  <main class="glos qf">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><span>Quelle fonction utiliser ?</span></nav>
    <div class="lhead"><h1>Quelle fonction ${esc(sw.nom)} utiliser ?</h1><p>Choisissez ce que vous voulez obtenir : la fonction, un exemple de formule à adapter et la leçon animée.</p></div>
    <div class="qfs"><label class="sr-only" for="qfq">Décrire votre besoin</label><input id="qfq" type="search" autocomplete="off" placeholder="Ex. : compter les oui, calculer un âge, #N/A…"></div>
    <nav class="chips qfn" aria-label="Thèmes">${besoins.map(g=>`<a class="chip" href="#${g.id}">${esc(g.titre)}</a>`).join("")}</nav>
    <p class="qfnone" id="qfnone" hidden>Aucun besoin ne correspond. Essayez un autre mot, ou parcourez les thèmes.</p>
${besoins.map(g=>`    <section class="gsec qfg" id="${g.id}"><h2>${esc(g.titre)}</h2><ul class="qfl">${g.items.map(card).join("")}</ul></section>`).join("\n")}
    <section class="gsec"><h2>Questions fréquentes</h2>
${faq.map(([q,a])=>`<h3 class="tq">${esc(q)}</h3><p class="tsub">${esc(a)}</p>`).join("\n")}
    </section>
    <a class="xhub" href="../${TRAD_ID}/"><span class="xlk-i" aria-hidden="true">⇄</span><span><small>Outil gratuit</small><b>Traduire une formule anglaise en français</b></span><span aria-hidden="true">→</span></a>
  </main>
</div>
<script src="../../assets/app.js"></script>
<script src="../../assets/besoins.js"></script>
</body>
</html>
`;}
function routePage(p,{sw}){
  const url=`${SITE.url}${sw.id}/parcours/${p.id}/`;
  const title=`${p.titre} : parcours ${sw.nom} en ${p.items.length} leçons animées | ${SITE.nom}`;
  const desc=cutDesc(`${p.resume} Parcours gratuit de ${p.items.length} leçons animées.`);
  const ld={"@context":"https://schema.org","@type":"Course",name:p.titre,description:p.resume,inLanguage:"fr",isAccessibleForFree:true,url,provider:{"@type":"Organization",name:SITE.nom,url:SITE.url},
    hasPart:p.items.map(l=>({"@type":"LearningResource",name:l.titre,url:`${SITE.url}${sw.id}/${l.id}/`}))};
  return head({title,desc,url,root:"../../../",ld,noindex:sw.disponible!==true})+`  <main id="route" style="--k:var(--${p.couleur})">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../../">Accueil</a><span aria-hidden="true">›</span><a href="../../">${esc(sw.nom)}</a><span aria-hidden="true">›</span><a href="../../#routes">Parcours guidés</a><span aria-hidden="true">›</span><span>${esc(p.titre)}</span></nav>
    <div class="lhead">
      <div class="meta"><span class="tag">${`<svg viewBox="0 0 24 24">${PICO}</svg>`}Parcours guidé</span><span>${p.items.length} leçons · ${esc(p.pour)}</span></div>
      <h1>${esc(p.titre)}</h1>
      <p>${esc(p.resume)}</p>
    </div>
    <div class="rprog"><div class="tp"><i id="rbar"></i></div><span id="rcount">0 sur ${p.items.length} vue</span></div>
    <a class="resume" id="rgo" href="../../${p.items[0].id}/?parcours=${p.id}"><span><small>Commencer le parcours</small><b>${esc(p.items[0].titre)}</b></span><span aria-hidden="true">→</span></a>
    <ol class="rlist">
${p.items.map((l,i)=>`<li data-id="${l.id}"><a href="../../${l.id}/?parcours=${p.id}"><span class="rnum">${i+1}</span><span class="rt"><b>${esc(l.titre)}</b><small>${esc(l.resume)}</small></span><span class="rs">${bars(l.niveau)}</span></a></li>`).join("\n")}
    </ol>
  </main>
</div>
<script src="../../../assets/app.js"></script>
<script>
(function(){
  const items=[...document.querySelectorAll(".rlist li")],n=items.length;let done=0,next=null;
  items.forEach(li=>{if(seen.includes(li.dataset.id)){li.classList.add("done");done++;}else if(!next)next=li;});
  $("#rbar").style.width=done/n*100+"%";
  $("#rcount").textContent=done===n?"✓ Parcours terminé":done+" sur "+n+" vue"+(done>1?"s":"");
  const go=$("#rgo");
  if(!next)go.remove();
  else if(done){go.href=next.querySelector("a").getAttribute("href");go.querySelector("small").textContent="Continuer le parcours";go.querySelector("b").textContent=next.querySelector("b").textContent;}
})();
</script>
</body>
</html>
`;}

/* ---------- écriture ---------- */
for(const sw of SOFTS)fs.rmSync(sw.id,{recursive:true,force:true});
fs.rmSync("assets",{recursive:true,force:true});
fs.rmSync("fichiers",{recursive:true,force:true});
write("index.html",rootHome());
write("racine/index.html",rootHome(true));
for(const f of ["favicon.svg","favicon-48.png","favicon-192.png","apple-touch-icon.png"])fs.copyFileSync(`src/${f}`,`racine/${f}`);
fs.copyFileSync("src/favicon-48.png","racine/favicon.ico");
write("racine/robots.txt",`User-agent: *\nAllow: /\n\nSitemap: ${SITE.url}sitemap.xml\nSitemap: ${SITE.url}sitemap.txt\n`);
write("racine/.nojekyll","");
/* 404 de la racine du domaine : les anciennes adresses /Formation-Excel/… (ancien nom du site) renvoient vers /clic-par-clic/… */
fs.writeFileSync("racine/404.html",`<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex"><title>Page introuvable | ${SITE.nom}</title>
<script>(function(){var p=location.pathname;if(p.toLowerCase().indexOf("/formation-excel")===0){var r=p.slice(16);while(r.charAt(0)==="/")r=r.slice(1);location.replace("${SITE.url}"+r+location.search+location.hash);}})();</script>
<style>body{margin:0;font:16px/1.5 system-ui,sans-serif;background:#f4f6fa;color:#1d2433;display:grid;place-items:center;min-height:100vh;padding:16px;box-sizing:border-box}main{max-width:460px;text-align:center}a{color:#2f4b7c;font-weight:600}</style></head>
<body><main><h1>Page introuvable</h1><p>Cette adresse n'existe plus. Les leçons sont sur <a href="${SITE.url}">Clic par clic</a>.</p></main></body></html>
`);
let nFiles=0;const urls=[SITE.url];
for(const c of CTX){EXOS[c.sw.id]=c.exercices||[];GLOS[c.sw.id]=c.fonctions||[];}
for(const ctx of CTX){const{sw,lessons,parcours}=ctx;
  const live=sw.disponible===true;
  write(`${sw.id}/index.html`,softHome(ctx));if(live)urls.push(`${SITE.url}${sw.id}/`);
  lessons.forEach((l,i)=>write(`${sw.id}/${l.id}/index.html`,lessonPage(l,i,ctx)));
  if((ctx.fonctions||[]).length){write(`${sw.id}/fonctions-francais-anglais/index.html`,glossaryPage(ctx.fonctions,ctx));if(live)urls.push(`${SITE.url}${sw.id}/fonctions-francais-anglais/`);
    write(`${sw.id}/${TRAD_ID}/index.html`,tradPage(ctx));if(live)urls.push(`${SITE.url}${sw.id}/${TRAD_ID}/`);}
  if((ctx.besoins||[]).length){write(`${sw.id}/${BESOIN_ID}/index.html`,besoinPage(ctx));if(live)urls.push(`${SITE.url}${sw.id}/${BESOIN_ID}/`);}
  const exos=ctx.exercices||[];
  if(exos.length){write(`${sw.id}/exercices/index.html`,exercisesIndex(exos,ctx));if(live)urls.push(`${SITE.url}${sw.id}/exercices/`);
    exos.forEach((x,i)=>{write(`${sw.id}/${x.id}/index.html`,exercisePage(x,i,exos,ctx));if(live)urls.push(`${SITE.url}${sw.id}/${x.id}/`);});}
  parcours.forEach(p=>{write(`${sw.id}/parcours/${p.id}/index.html`,routePage(p,ctx));if(live)urls.push(`${SITE.url}${sw.id}/parcours/${p.id}/`);});
  if(live)lessons.forEach(l=>urls.push(`${SITE.url}${sw.id}/${l.id}/`));
  lessons.filter(l=>l.hasFile).forEach(l=>{const wb=lessonWorkbook(l,`${SITE.url}${sw.id}/${l.id}/`);fs.mkdirSync(`fichiers/${sw.id}`,{recursive:true});fs.writeFileSync(`fichiers/${sw.id}/${l.id}.xlsx`,buildXlsx({sheets:wb.sheets}));nFiles++;});
}
/* feuille de style allégée : sans commentaires ni retours à la ligne */
write("assets/app.css",fs.readFileSync("src/style.css","utf8").replace(/\/\*[\s\S]*?\*\//g,"").replace(/\s*\n\s*/g," ").replace(/\s*([{};,])\s*(?![^"]*"\))/g,"$1"));
for(const f of ["favicon.svg","favicon-48.png","favicon-192.png","apple-touch-icon.png","icon-512.png"])fs.copyFileSync(`src/${f}`,`assets/${f}`);
/* site installable : manifeste et script minimal (pas de mode hors connexion) */
write("manifest.webmanifest",JSON.stringify({id:"./",name:SITE.nom,short_name:SITE.nom,description:"Leçons animées gratuites : Excel, Word, PowerPoint et les bases de l'ordinateur.",lang:"fr",start_url:"./",scope:"./",display:"standalone",background_color:"#f4f6fa",theme_color:"#2f4b7c",icons:[{src:"assets/favicon-192.png",sizes:"192x192",type:"image/png"},{src:"assets/icon-512.png",sizes:"512x512",type:"image/png"}]},null,1)+"\n");
write("sw.js","/* Script minimal : nécessaire à l'installation, sans mise en cache (le site reste toujours à jour). */\nself.addEventListener(\"install\",()=>self.skipWaiting());\nself.addEventListener(\"activate\",e=>e.waitUntil(self.clients.claim()));\nself.addEventListener(\"fetch\",()=>{});\n");
for(const f of fs.readdirSync("src/og"))fs.copyFileSync(`src/og/${f}`,`assets/${f}`);
fs.mkdirSync("assets/fonts",{recursive:true});for(const f of fs.readdirSync("src/fonts"))fs.copyFileSync(`src/fonts/${f}`,`assets/fonts/${f}`);
fs.copyFileSync("src/favicon-48.png","favicon.ico");
for(const f of new Set(["app.js","home.js","root.js","exercices.js","traducteur.js","besoins.js",...CTX.map(c=>c.sw.lecteur),...ALL.filter(l=>l.lecteur).map(l=>l.lecteur)]))write(`assets/${f}`,fs.readFileSync(`src/${f}`,"utf8"));
/* Date de dernière modification de chaque page : empreinte du HTML gardée dans dates.json (fichier généré) */
const DATES=fs.existsSync("dates.json")?readJson("dates.json"):{},today=new Date().toISOString().slice(0,10),NEWD={};
/* ---------- questions fréquentes : /questions/<id>/ et /questions/ ---------- */
const QUESTIONS=qList();
const findL=k=>{const[s,id]=k.split("/"),x=ALL.find(y=>y.sw.id===s&&y.id===id);if(!x)throw new Error(`questions : leçon « ${k} » introuvable`);return x;};
const findP=k=>{const[s,id]=k.split("/"),c=CTX.find(c=>c.sw.id===s),p=c&&c.parcours.find(p=>p.id===id);if(!p)throw new Error(`questions : parcours « ${k} » introuvable`);return{sw:c.sw,p};};
function questionPage(q){
  const url=`${SITE.url}questions/${q.id}/`,desc=cutDesc(q.reponse);
  const ld={"@context":"https://schema.org","@type":"Article",headline:q.question,description:desc,inLanguage:"fr",url,isAccessibleForFree:true,author:{"@type":"Organization",name:SITE.nom,url:SITE.url},publisher:{"@type":"Organization",name:SITE.nom,url:SITE.url}};
  const crumbs={"@context":"https://schema.org","@type":"BreadcrumbList",itemListElement:[{"@type":"ListItem",position:1,name:"Accueil",item:SITE.url},{"@type":"ListItem",position:2,name:"Questions fréquentes",item:`${SITE.url}questions/`},{"@type":"ListItem",position:3,name:q.question,item:url}]};
  const link=k=>{const l=findL(k);return`../../${l.sw.id}/${l.id}/`;};
  const blocs=(q.blocs||[]).map(b=>`<h2 class="qh">${esc(b.h)}</h2>${b.p?`<p>${esc(b.p)}</p>`:""}${b.etapes?`<ol class="qsteps">${b.etapes.map(([t,x,k])=>`<li><b>${esc(t)}</b>${esc(x)}${k?` <a href="${link(k)}">Voir la leçon animée</a>`:""}</li>`).join("")}</ol>`:""}${b.liste?`<ul>${b.liste.map(x=>`<li>${esc(x)}</li>`).join("")}</ul>`:""}`).join("\n");
  const P=q.parcours&&findP(q.parcours);
  const cards=(q.lecons||[]).map(findL);
  return head({title:`${q.titreSeo||q.question} | ${SITE.nom}`,desc,url,root:"../../",ld,extra:`<script type="application/ld+json">${JSON.stringify(crumbs).replace(/</g,"\\u003c")}</script>\n`})+`  <main class="qpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">Questions fréquentes</a><span aria-hidden="true">›</span><span>${esc(SWN[q.logiciel]||"")}</span></nav>
    <div class="lhead"><div class="meta"><span>Question fréquente · ${esc(SWN[q.logiciel]||"")}</span></div><h1>${esc(q.question)}</h1></div>
    <p class="qrep"><b>En bref :</b> ${esc(q.reponse)}</p>
    <section class="guide qguide">
${blocs}
${q.conseil?`<h2 class="qh">Le conseil</h2><p>${esc(q.conseil)}</p>`:""}
    </section>
${P?`    <a class="resume" href="../../${P.sw.id}/parcours/${P.p.id}/"><span><small>Tout dans l'ordre : parcours guidé ${esc(P.sw.nom)}</small><b>${esc(P.p.titre)}</b></span><span aria-hidden="true">→</span></a>`:""}
${cards.length?`    <section class="also"><h2>Les leçons animées</h2><div class="also-l">${cards.map(x=>`<a href="../../${x.sw.id}/${x.id}/"><b>${esc(x.titre)}</b><small>${esc(x.sw.nom)} · ${esc(x.resume)}</small></a>`).join("")}</div></section>`:""}
    <p class="qback"><a href="../">← Toutes les questions fréquentes</a></p>
  </main>
</div>
<script src="../../assets/app.js"></script>
</body>
</html>
`;}
function questionsIndex(){
  const url=`${SITE.url}questions/`;
  const groups=["informatique","word","excel","powerpoint","multi"].map(s=>[s,QUESTIONS.filter(q=>q.logiciel===s)]).filter(([,l])=>l.length);
  return head({title:`Questions fréquentes sur Word, Excel et PowerPoint | ${SITE.nom}`,desc:cutDesc("Les questions que se posent les étudiants sur Word, Excel et PowerPoint : rapport de stage, page de garde, pourcentages, moyenne, soutenance… Réponse courte et leçons animées."),url,root:"../",ld:{"@context":"https://schema.org","@type":"CollectionPage",name:"Questions fréquentes",url,inLanguage:"fr"}})+`  <main class="qpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span aria-hidden="true">›</span><span>Questions fréquentes</span></nav>
    <div class="lhead"><h1>Questions fréquentes</h1><p>Une réponse courte à chaque question, puis les leçons animées pour voir le geste.</p></div>
${groups.map(([s,l])=>`    <section class="also"><h2>${esc(SWN[s])}</h2><div class="also-l">${l.map(q=>`<a href="${q.id}/"><b>${esc(q.question)}</b><small>${esc(cutDesc(q.reponse))}</small></a>`).join("")}</div></section>`).join("\n")}
  </main>
</div>
<script src="../assets/app.js"></script>
</body>
</html>
`;}
if(QUESTIONS.length){write("questions/index.html",questionsIndex());urls.push(`${SITE.url}questions/`);
  QUESTIONS.forEach(q=>{write(`questions/${q.id}/index.html`,questionPage(q));urls.push(`${SITE.url}questions/${q.id}/`);});}
/* ---------- glossaire : /glossaire/<id>/ et /glossaire/ ---------- */
const GSW=["excel","word","powerpoint","informatique"];
function glossTerm(g){
  const url=`${SITE.url}glossaire/${g.id}/`,sw=SWN[g.logiciel];
  const lecons=g.lecons.map(findL),lies=g.lies.map(id=>{const x=GLOSSAIRE.find(y=>y.id===id);if(!x)throw new Error(`glossaire : mot lié « ${id} » introuvable`);return x;});
  const ld={"@context":"https://schema.org","@graph":[
    {"@type":"DefinedTerm",name:g.mot,description:g.definition,url,inDefinedTermSet:`${SITE.url}glossaire/`},
    {"@type":"BreadcrumbList",itemListElement:[{"@type":"ListItem",position:1,name:"Accueil",item:SITE.url},{"@type":"ListItem",position:2,name:"Glossaire",item:`${SITE.url}glossaire/`},{"@type":"ListItem",position:3,name:g.mot,item:url}]}]};
  return head({title:`${g.mot} : définition simple (${g.logiciel==="informatique"?"informatique":sw}) | ${SITE.nom}`,desc:cutDesc(`${g.mot} : ${g.court} Définition simple, exemple et leçon animée gratuite.`),url,root:"../../",ld})+`  <main class="qpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">Glossaire</a><span aria-hidden="true">›</span><span>${esc(sw)}</span></nav>
    <div class="lhead"><div class="meta"><span>Glossaire · ${esc(sw)}</span></div><h1>${esc(g.mot)}</h1></div>
    <p class="qrep"><b>En bref :</b> ${esc(g.court)}</p>
    <section class="guide qguide">
      <h2 class="qh">Définition</h2><p>${esc(g.definition)}</p>
      <h2 class="qh">Exemple</h2><p class="gex">${esc(g.exemple)}</p>
    </section>
    <section class="also"><h2>Voir le geste en animation</h2><div class="also-l">${lecons.map(x=>`<a href="../../${x.sw.id}/${x.id}/"><b>${esc(x.titre)}</b><small>${esc(x.sw.nom)} · ${esc(x.resume)}</small></a>`).join("")}</div></section>
${lies.length?`    <p class="glink">Mots liés : ${lies.map(x=>`<a href="../${x.id}/">${esc(x.mot)}</a>`).join(" · ")}</p>`:""}
    <p class="qback"><a href="../">← Tout le glossaire</a></p>
  </main>
</div>
<script src="../../assets/app.js"></script>
</body>
</html>
`;}
function glossIndex(){
  const url=`${SITE.url}glossaire/`;
  const ld={"@context":"https://schema.org","@type":"DefinedTermSet",name:"Glossaire Clic par clic",url,inLanguage:"fr",hasDefinedTerm:GLOSSAIRE.map(g=>({"@type":"DefinedTerm",name:g.mot,description:g.court,url:`${url}${g.id}/`}))};
  return head({title:`Glossaire Excel, Word, PowerPoint : définitions simples | ${SITE.nom}`,desc:cutDesc("Les mots d'Excel, de Word, de PowerPoint et de l'ordinateur expliqués simplement : référence absolue, saut de section, masque, PDF, Cci… Avec exemple et leçon animée."),url,root:"../",ld})+`  <main class="qpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span aria-hidden="true">›</span><span>Glossaire</span></nav>
    <div class="lhead"><h1>Glossaire</h1><p>Un mot vous bloque ? Une définition courte, un exemple, puis la leçon animée pour voir le geste.</p></div>
    <div class="tools"><input id="gq" type="search" placeholder="Chercher un mot : cellule, saut de section, PDF…" aria-label="Chercher un mot"></div>
${GSW.map(s=>[s,GLOSSAIRE.filter(g=>g.logiciel===s).sort((a,b)=>a.mot.localeCompare(b.mot,"fr"))]).filter(([,l])=>l.length).map(([s,l])=>`    <section class="also gsec"><h2>${esc(SWN[s])}</h2><div class="also-l">${l.map(g=>`<a href="${g.id}/" data-s="${esc(norm(g.mot+" "+g.court+" "+g.motsCles))}"><b>${esc(g.mot)}</b><small>${esc(g.court)}</small></a>`).join("")}</div></section>`).join("\n")}
    <p class="gnone" id="gnone" hidden>Aucun mot ne correspond. Essayez la recherche de l'<a href="../">accueil</a>.</p>
  </main>
</div>
<script src="../assets/app.js"></script>
<script>(function(){const q=document.getElementById("gq"),n=s=>s.toLowerCase().normalize("NFD").replace(/[\\u0300-\\u036f]/g,"");
q.addEventListener("input",()=>{const v=n(q.value.trim());let any=0;document.querySelectorAll(".gsec").forEach(sec=>{let k=0;sec.querySelectorAll("a[data-s]").forEach(a=>{const ok=!v||a.dataset.s.includes(v);a.hidden=!ok;if(ok)k++;});sec.hidden=!k;any+=k;});document.getElementById("gnone").hidden=!!any;});})();</script>
</body>
</html>
`;}
if(GLOSSAIRE.length){const vus=new Set();
  for(const g of GLOSSAIRE){if(!/^[a-z0-9-]+$/.test(g.id)||vus.has(g.id))throw new Error(`glossaire : id invalide ou en double « ${g.id} »`);vus.add(g.id);
    write(`glossaire/${g.id}/index.html`,glossTerm(g));urls.push(`${SITE.url}glossaire/${g.id}/`);}
  write("glossaire/index.html",glossIndex());urls.push(`${SITE.url}glossaire/`);}
/* ---------- nouveautés : /nouveautes/ ---------- */
const MOIS=["janvier","février","mars","avril","mai","juin","juillet","août","septembre","octobre","novembre","décembre"];
const dateFr=d=>{const[y,m,j]=d.split("-").map(Number);return`${j===1?"1er":j} ${MOIS[m-1]} ${y}`;};
function nouveautesPage(){
  const url=`${SITE.url}nouveautes/`,jours=[...new Set(NOUVEAUTES.map(n=>n.date))].sort().reverse();
  const ld={"@context":"https://schema.org","@type":"CollectionPage",name:"Nouveautés",url,inLanguage:"fr"};
  return head({title:`Nouveautés : leçons et outils ajoutés | ${SITE.nom}`,desc:cutDesc("Les dernières leçons Excel, Word, PowerPoint et informatique, et les derniers outils gratuits ajoutés au site, avec leur date."),url,root:"../",ld})+`  <main class="qpage">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span aria-hidden="true">›</span><span>Nouveautés</span></nav>
    <div class="lhead"><h1>Nouveautés</h1><p>Ce qui a été ajouté au site, du plus récent au plus ancien.</p></div>
${jours.map(j=>`    <section class="also nsec"><h2>${dateFr(j)}</h2><ul class="nlist">${NOUVEAUTES.filter(n=>n.date===j).map(n=>`<li><b>${esc(n.titre)}</b><span>${esc(n.texte)}</span>${(n.liens||[]).length?`<span class="nl">${n.liens.map(([t,h])=>`<a href="../${h}">${esc(t)}</a>`).join(" · ")}</span>`:""}</li>`).join("")}</ul></section>`).join("\n")}
  </main>
</div>
<script src="../assets/app.js"></script>
</body>
</html>
`;}
if(NOUVEAUTES.length){
  for(const n of NOUVEAUTES)for(const[,h]of n.liens||[])if(!fs.existsSync(`${h}index.html`))throw new Error(`nouveautés : lien introuvable « ${h} » (${n.titre})`);
  write("nouveautes/index.html",nouveautesPage());urls.push(`${SITE.url}nouveautes/`);}
/* ---------- modèles à télécharger : /modeles/<id>/ et /modeles/ ---------- */
const MODELES=fs.existsSync("content/modeles.json")?readJson("content/modeles.json"):[];
const EXT={docx:["Word","application/vnd.openxmlformats-officedocument.wordprocessingml.document"],xlsx:["Excel","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"],pptx:["PowerPoint","application/vnd.openxmlformats-officedocument.presentationml.presentation"]};
const DLI=`<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg>`;
function modelePage(m){
  const url=`${SITE.url}modeles/${m.id}/`,ext=m.fichier.split(".").pop(),[app,mime]=EXT[ext];
  const ko=Math.max(1,Math.round(fs.statSync(`src/modeles/${m.fichier}`).size/1024));
  const desc=cutDesc(`${m.resume} Gratuit, sans inscription, pour ${app} (Microsoft 365).`);
  const link=k=>{const l=findL(k);return{href:`../../${l.sw.id}/${l.id}/`,titre:l.titre};};
  const ld={"@context":"https://schema.org","@graph":[
    {"@type":"DigitalDocument",name:m.titre,description:m.resume,url,inLanguage:"fr",isAccessibleForFree:true,encodingFormat:mime,
     author:{"@type":"Organization",name:SITE.nom,url:SITE.url},image:m.apercus.map(([f])=>`${SITE.url}fichiers/modeles/${f}`)},
    {"@type":"FAQPage",mainEntity:m.faq.map(([q,a])=>({"@type":"Question",name:q,acceptedAnswer:{"@type":"Answer",text:a}}))},
    {"@type":"BreadcrumbList",itemListElement:[{"@type":"ListItem",position:1,name:"Accueil",item:SITE.url},{"@type":"ListItem",position:2,name:"Modèles gratuits",item:`${SITE.url}modeles/`},{"@type":"ListItem",position:3,name:m.titre,item:url}]}]};
  const autres=MODELES.filter(x=>x.id!==m.id);
  const P=m.lien&&(()=>{const[s,,id]=m.lien[0].split("/");const c=CTX.find(c=>c.sw.id===s),pp=c&&c.parcours.find(p=>p.id===id);if(!pp)throw new Error(`modeles.json : parcours « ${m.lien[0]} » introuvable`);return{sw:c.sw,p:pp};})();
  return head({title:`${m.titreSeo||m.titre} | ${SITE.nom}`,desc,url,root:"../../",ld})+`  <main class="qpage mod">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../../">Accueil</a><span aria-hidden="true">›</span><a href="../">Modèles gratuits</a><span aria-hidden="true">›</span><span>${esc(app)}</span></nav>
    <div class="lhead"><div class="meta"><span>Modèle gratuit · ${esc(app)}</span></div><h1>${esc(m.titre)}</h1><p>${esc(m.resume)}</p></div>
    <a class="dl mdl" href="../../fichiers/modeles/${m.fichier}" download="${m.fichier}" data-dl="${m.id}">${DLI}<span><b>Télécharger le modèle</b><small>${esc(app)} · fichier .${ext} · ${ko} Ko · gratuit, sans inscription</small></span></a>
    <section class="mshots" aria-label="Aperçu">${m.apercus.map(([f,t,lg])=>`<figure${lg?' class="wide"':""}><img src="../../fichiers/modeles/${f}" alt="${esc(t)}" loading="lazy" decoding="async"><figcaption>${esc(t)}</figcaption></figure>`).join("")}</section>
    <section class="guide qguide">
      <h2 class="qh">Ce que contient le modèle</h2>
      <ul class="mlist">${m.contenu.map(([t,k])=>{const l=k&&link(k);return`<li><span class="mok" aria-hidden="true">✓</span><span>${esc(t)}${l?` <a href="${l.href}">Voir la leçon : ${esc(l.titre)}</a>`:""}</span></li>`;}).join("")}</ul>
      <h2 class="qh">Comment l'utiliser</h2>
      <ol class="qsteps">${m.etapes.map(([t,x])=>`<li><b>${esc(t)}</b>${esc(x)}</li>`).join("")}</ol>
      <h2 class="qh">Questions fréquentes</h2>
${m.faq.map(([q,a])=>`      <h3 class="tq">${esc(q)}</h3><p>${esc(a)}</p>`).join("\n")}
    </section>
${P?`    <a class="resume" href="../../${P.sw.id}/parcours/${P.p.id}/"><span><small>${esc(m.lien[1])}</small><b>${esc(P.p.titre)}</b></span><span aria-hidden="true">→</span></a>`:""}
${autres.length?`    <section class="also"><h2>Autres modèles gratuits</h2><div class="also-l">${autres.map(x=>`<a href="../${x.id}/"><b>${esc(x.titre)}</b><small>${esc(x.resume)}</small></a>`).join("")}</div></section>`:""}
    <p class="qback"><a href="../">← Tous les modèles gratuits</a></p>
  </main>
</div>
<script src="../../assets/app.js"></script>
</body>
</html>
`;}
function modelesIndex(){
  const url=`${SITE.url}modeles/`;
  return head({title:`Modèles Word, Excel et PowerPoint gratuits pour étudiants | ${SITE.nom}`,desc:cutDesc("Modèles gratuits à télécharger pour les étudiants : rapport de stage, mémoire, lettre de motivation et compte rendu Word, soutenance PowerPoint, suivi des candidatures Excel. Prêts à remplir, avec les leçons animées pour chaque réglage."),url,root:"../",
    ld:{"@context":"https://schema.org","@type":"CollectionPage",name:"Modèles gratuits",url,inLanguage:"fr",hasPart:MODELES.map(m=>({"@type":"DigitalDocument",name:m.titre,url:`${url}${m.id}/`}))}})+`  <main class="qpage mod">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span aria-hidden="true">›</span><span>Modèles gratuits</span></nav>
    <div class="lhead"><h1>Modèles gratuits à télécharger</h1><p>Des fichiers prêts à remplir, réglés comme le montrent les leçons animées. Gratuits, sans inscription.</p></div>
    <div class="mgrid">${MODELES.map(m=>`<a class="mcard" href="${m.id}/"><img src="../fichiers/modeles/${m.apercus[0][0]}" alt="" loading="lazy" decoding="async"><span><small>${esc(EXT[m.fichier.split(".").pop()][0])}</small><b>${esc(m.titre)}</b><span>${esc(m.resume)}</span></span></a>`).join("")}</div>
  </main>
</div>
<script src="../assets/app.js"></script>
</body>
</html>
`;}
if(MODELES.length){fs.mkdirSync("fichiers/modeles",{recursive:true});
  for(const m of MODELES){if(!/^[a-z0-9-]+$/.test(m.id))throw new Error(`modeles.json : id invalide « ${m.id} »`);
    fs.copyFileSync(`src/modeles/${m.fichier}`,`fichiers/modeles/${m.fichier}`);
    for(const [f] of m.apercus)fs.copyFileSync(`src/modeles/images/${f}`,`fichiers/modeles/${f}`);
    write(`modeles/${m.id}/index.html`,modelePage(m));urls.push(`${SITE.url}modeles/${m.id}/`);}
  write("modeles/index.html",modelesIndex());urls.push(`${SITE.url}modeles/`);}
for(const u of urls){const f=u.slice(SITE.url.length)+"index.html",h=fs.existsSync(f)?crypto.createHash("sha1").update(fs.readFileSync(f)).digest("hex").slice(0,16):"";
  NEWD[u]=DATES[u]&&DATES[u].h===h?DATES[u]:{h,d:today};}
write("dates.json",JSON.stringify(NEWD,null,0).replace(/},/g,"},\n")+"\n");
write("sitemap.xml",`<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${urls.map(u=>`  <url><loc>${u}</loc><lastmod>${NEWD[u].d}</lastmod></url>`).join("\n")}\n</urlset>\n`);
fs.copyFileSync("sitemap.xml","racine/sitemap.xml");
/* même liste en texte simple (une adresse par ligne), format accepté par Google : à envoyer si le sitemap XML reste « impossible à récupérer » */
write("sitemap.txt",urls.join("\n")+"\n");fs.copyFileSync("sitemap.txt","racine/sitemap.txt"); /* même sitemap à la racine du domaine, pour la propriété Search Console https://mehdinourreddine62.github.io/ */
/* ---------- mentions légales ---------- */
{const C="https://github.com/mehdinourreddine62/clic-par-clic/issues";
write("mentions-legales/index.html",head({title:`Mentions légales | ${SITE.nom}`,desc:`Mentions légales et politique de confidentialité du site ${SITE.nom} : éditeur, hébergeur, données personnelles, mesure d'audience sans cookie.`,url:`${SITE.url}mentions-legales/`,root:"../",ld:{"@context":"https://schema.org","@type":"WebPage",name:"Mentions légales",url:`${SITE.url}mentions-legales/`}})+`  <main class="legal">
    <nav class="crumbs" aria-label="Fil d'Ariane"><a href="../">Accueil</a><span>›</span><span>Mentions légales</span></nav>
    <h1>Mentions légales et confidentialité</h1>
    <h2>Éditeur du site</h2>
    <p>${esc(SITE.nom)} est un site personnel et non professionnel, édité par un particulier qui a choisi de ne pas rendre public son nom, comme le permet l'article 6 de la loi n° 2004-575 du 21 juin 2004 pour la confiance dans l'économie numérique. Ses coordonnées ont été communiquées à l'hébergeur.</p>
    <p>Contact : en ouvrant un message sur la page <a href="${C}">${C.replace("https://","")}</a> (compte GitHub gratuit nécessaire).</p>
    <h2>Hébergement</h2>
    <p>GitHub Pages, service de GitHub, Inc., 88 Colin P. Kelly Jr. Street, San Francisco, CA 94107, États-Unis — <a href="https://github.com">github.com</a>.</p>
    <h2>Contenus et marques</h2>
    <p>Les leçons, animations et textes sont proposés gratuitement, à titre pédagogique. Vous pouvez partager librement les liens vers ce site ; toute reproduction des contenus doit citer ${esc(SITE.nom)} et rester non commerciale.</p>
    <p>Microsoft, Excel, Word et Microsoft 365 sont des marques de Microsoft Corporation. ${esc(SITE.nom)} est un site indépendant, ni affilié à Microsoft, ni approuvé par Microsoft. Les écrans présentés sont des reconstitutions simplifiées.</p>
    <p>Malgré le soin apporté aux leçons, une erreur reste possible : n'hésitez pas à la signaler par le contact ci-dessus.</p>
    <h2>Données personnelles</h2>
    <ul>
      <li>Le site ne demande aucune inscription, ne contient aucun formulaire et ne collecte ni nom, ni adresse e-mail.</li>
      <li>Aucun cookie publicitaire ni de suivi n'est utilisé.</li>
      <li>Mesure d'audience : le site utilise <a href="https://www.goatcounter.com">GoatCounter</a>, un outil sans cookie qui ne conserve que des statistiques anonymes et globales (pages vues, site de provenance, pays, type d'appareil et de navigateur), ainsi que quelques actions anonymes (partage d'une page, avis sur une leçon, ajout à « Mes leçons », texte d'une recherche qui n'a donné aucun résultat). Il ne permet pas de suivre un visiteur d'une page à l'autre ni de l'identifier.</li>
      <li>Votre progression (leçons vues), vos leçons gardées dans « Mes leçons » et vos réglages d'affichage sont enregistrés uniquement dans votre navigateur, sur votre appareil. Ils ne sont jamais envoyés au site ; vous pouvez les effacer en supprimant les données de navigation.</li>
      <li>Comme pour tout site, l'hébergeur GitHub reçoit techniquement l'adresse IP des visiteurs pour afficher les pages.</li>
      <li>Les polices de caractères sont hébergées sur le site lui-même : aucun appel n'est fait à Google ni à un autre service.</li>
    </ul>
    <p>Pour toute question sur ces données, utilisez le contact ci-dessus. Vous pouvez aussi vous adresser à la <a href="https://www.cnil.fr">CNIL</a>.</p>
    <p class="maj">Dernière mise à jour : 29 novembre 2026.</p>
  </main>
</div>
<script src="../assets/app.js"></script>
</body>
</html>
`);}
write("404.html",`<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex"><title>Page introuvable | ${esc(SITE.nom)}</title><style>body{font:16px system-ui,sans-serif;max-width:32em;margin:18vh auto;padding:0 16px;line-height:1.5}a{color:#147347}</style></head><body><h1>Page introuvable</h1><p>Cette page n'existe pas ou a été déplacée.</p><p><a href="${SITE.url}">Retour à toutes les leçons</a></p></body></html>\n`);
write(".nojekyll","");
console.log(CTX.map(c=>`${c.sw.nom}${c.sw.disponible===true?"":" (aperçu)"} : ${c.lessons.length} leçons, ${c.cats.length} rubriques, ${c.parcours.length} parcours`).join(" · ")+` · ${nFiles} fichiers Excel → site généré`);
