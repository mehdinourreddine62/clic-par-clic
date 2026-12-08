/* Commun à toutes les pages : utilitaires et thème */
/* ---------- utilitaires ---------- */
const $=s=>document.querySelector(s);
const esc=s=>String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
const ls=x=>x?x.split(" "):[];
/* vitesse des animations : 0,75 (lent), 1 (normal), 1,5 (rapide), mémorisée dans le navigateur */
let SPD=1;try{const v=+localStorage.getItem("cpc-vitesse");if([0.75,1,1.5].includes(v))SPD=v;}catch(e){}
const setSpd=v=>{SPD=v;document.documentElement.style.setProperty("--mv",(0.5/v).toFixed(3)+"s");document.documentElement.style.setProperty("--mv2",(0.45/v).toFixed(3)+"s");};setSpd(SPD);
const wait=ms=>new Promise(r=>setTimeout(r,ms/SPD));
const colIdx=s=>s.split("").reduce((a,c)=>a*26+c.charCodeAt(0)-64,0)-1;
const colName=i=>{let s="";i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26);}return s;};
const pRef=r=>{const m=r.replace(/\$/g,"").match(/^([A-Z]+)(\d+)$/);return{c:colIdx(m[1]),r:+m[2]-1};};
function pRange(s){s=s.replace(/[\$#]/g,"");const[a,b]=s.split(":");const p=pRef(a),q=b?pRef(b):p;return{c1:Math.min(p.c,q.c),r1:Math.min(p.r,q.r),c2:Math.max(p.c,q.c),r2:Math.max(p.r,q.r)};}
const REF=/(?<![A-Za-z0-9_.$!])\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?#?(?![A-Za-z0-9_(])/g;
function colorize(f){
  const refs=[],idx={};let html="";
  for(const p of f.split(/("[^"]*"?)/)){
    if(!p)continue;
    if(p[0]==='"'){html+=`<span class="tk-str">${esc(p)}</span>`;continue;}
    let last=0;
    p.replace(REF,(m,off)=>{html+=esc(p.slice(last,off));const k=m.replace(/\$/g,"");if(!(k in idx)){idx[k]=refs.length;refs.push(k);}html+=`<span class="tk-ref r${idx[k]%6}">${esc(m)}</span>`;last=off+m.length;return m;});
    html+=esc(p.slice(last));
  }
  return{html,refs};
}
function kind(v){
  if(v.startsWith("'"))return["",v.slice(1)];
  if(v[0]==="#")return["err",v];
  if(/^-?[\d  ]+(,\d+)?( ?[€%])?$/.test(v)||/^\d{2}\/\d{2}\/\d{4}( \d{2}:\d{2})?$/.test(v)||/^\d{1,2}:\d{2}$/.test(v))return["num",v];
  return["",v];
}
const norm=s=>s.toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g,"");
const bars=n=>`<span class="lvl" role="img" title="${LV[n]}" aria-label="${LV[n]}">${[1,2,3].map(k=>`<i class="${k<=n?"on":""}"></i>`).join("")}</span>`;
let seen=[];try{seen=JSON.parse(localStorage.getItem("cpc-seen")||"[]");}catch(e){}
function markSeen(id){if(seen.includes(id))return;seen.push(id);try{localStorage.setItem("cpc-seen",JSON.stringify(seen));}catch(e){}}

/* ---------- thème ---------- */
const root=document.documentElement,mqDark=matchMedia("(prefers-color-scheme: dark)");
const isDark=()=>root.dataset.theme?root.dataset.theme==="dark":mqDark.matches;
function themeBtn(){const d=isDark(),b=$("#theme");
  b.innerHTML=d?'<svg viewBox="0 0 16 16"><circle cx="8" cy="8" r="3.2"/><path d="M8 0h0a.8.8 0 0 1 .8.8v1.4a.8.8 0 0 1-1.6 0V.8A.8.8 0 0 1 8 0zm0 13h0a.8.8 0 0 1 .8.8v1.4a.8.8 0 0 1-1.6 0v-1.4A.8.8 0 0 1 8 13zM0 8a.8.8 0 0 1 .8-.8h1.4a.8.8 0 0 1 0 1.6H.8A.8.8 0 0 1 0 8zm13 0a.8.8 0 0 1 .8-.8h1.4a.8.8 0 0 1 0 1.6h-1.4A.8.8 0 0 1 13 8zM2.3 2.3a.8.8 0 0 1 1.2 0l1 1a.8.8 0 0 1-1.2 1.2l-1-1a.8.8 0 0 1 0-1.2zm9.2 9.2a.8.8 0 0 1 1.2 0l1 1a.8.8 0 0 1-1.2 1.2l-1-1a.8.8 0 0 1 0-1.2zm2.2-9.2a.8.8 0 0 1 0 1.2l-1 1a.8.8 0 0 1-1.2-1.2l1-1a.8.8 0 0 1 1.2 0zm-9.2 9.2a.8.8 0 0 1 0 1.2l-1 1a.8.8 0 0 1-1.2-1.2l1-1a.8.8 0 0 1 1.2 0z"/></svg><span class="tl">Mode clair</span>':'<svg viewBox="0 0 16 16"><path d="M6.2 1.2a7 7 0 1 0 8.6 8.6 5.6 5.6 0 0 1-8.6-8.6z"/></svg><span class="tl">Mode sombre</span>';
  b.setAttribute("aria-label",d?"Passer en mode clair":"Passer en mode sombre");}
try{const t=localStorage.getItem("cpc-theme");if(t==="dark"||t==="light")root.dataset.theme=t;}catch(e){}
$("#theme").onclick=()=>{const t=isDark()?"light":"dark";root.dataset.theme=t;try{localStorage.setItem("cpc-theme",t);}catch(e){}themeBtn();};
mqDark.addEventListener&&mqDark.addEventListener("change",themeBtn);
new MutationObserver(themeBtn).observe(root,{attributes:true,attributeFilter:["data-theme"]});
themeBtn();

/* ---------- partager : menu du téléphone, ou lien copié sur ordinateur ---------- */
function shareToast(t){let e=document.getElementById("stoast");if(!e){e=document.createElement("div");e.id="stoast";e.className="stoast";e.setAttribute("role","status");document.body.appendChild(e);}
  e.textContent=t;e.classList.remove("in");void e.offsetWidth;e.classList.add("in");clearTimeout(e._t);e._t=setTimeout(()=>e.classList.remove("in"),2600);}
async function sharePage(ev){const btn=ev&&ev.currentTarget;
  const c=document.querySelector('link[rel="canonical"]'),url=c?c.href:location.href,title=document.title.replace(/ \| [^|]+$/,"");
  try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"partage"+new URL(url).pathname,title:"Partage : "+title,event:true});}catch(e){}
  if(navigator.share&&matchMedia("(pointer: coarse)").matches){try{await navigator.share({title,url});}catch(e){}return;}
  const done=()=>{if(!btn)return;const l=btn.querySelector(".tl")||btn;if(!btn._t0)btn._t0=l.textContent;l.textContent="Lien copié ✓";btn.classList.add("copied");clearTimeout(btn._tt);btn._tt=setTimeout(()=>{l.textContent=btn._t0;btn.classList.remove("copied");},2200);};
  try{await navigator.clipboard.writeText(url);done();shareToast("Lien copié : collez-le où vous voulez");}
  catch(e){const t=document.createElement("textarea");t.value=url;document.body.appendChild(t);t.select();let ok=false;try{ok=document.execCommand("copy");}catch(_){}t.remove();if(ok)done();shareToast(ok?"Lien copié : collez-le où vous voulez":url);}
}
document.querySelectorAll("[data-share]").forEach(b=>b.addEventListener("click",sharePage));
/* téléchargement d'un modèle : compté dans GoatCounter */
document.querySelectorAll("[data-dl]").forEach(a=>a.addEventListener("click",()=>{try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"telechargement-modele/"+a.dataset.dl,title:"Modèle téléchargé : "+a.dataset.dl,event:true});}catch(e){}}));

/* ---------- avis sur la leçon : compté dans GoatCounter, sans cookie ---------- */
(function(){const a=document.getElementById("avis");if(!a)return;
  const c=document.querySelector('link[rel="canonical"]'),path=c?new URL(c.href).pathname:location.pathname;
  const titre=document.title.replace(/ \| [^|]+$/,"");
  const count=(ev,lib)=>{try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:ev+path,title:lib+" : "+titre,event:true});}catch(e){}};
  const msg={oui:"Merci ! Partagez-la avec vos camarades.",non:"Merci, elle sera améliorée."};
  const raisons={"trop-rapide":"Trop rapide","pas-clair":"Pas clair","pas-ce-que-je-cherchais":"Pas ce que je cherchais"};
  let st={};try{st=JSON.parse(localStorage.getItem("cpc-avis")||"{}");}catch(e){}
  const save=v=>{try{st[path]=v;localStorage.setItem("cpc-avis",JSON.stringify(st));}catch(e){}};
  const done=(v,extra)=>{a.innerHTML=`<span class="aq">${msg[v]}</span>`+(extra||"");a.classList.add("fait");};
  const ask=()=>{a.innerHTML=`<span class="aq">Qu’est-ce qui n’allait pas ?</span>`+Object.entries(raisons).map(([k,t])=>`<button type="button" data-raison="${k}">${t}</button>`).join("");
    a.querySelectorAll("[data-raison]").forEach(b=>b.addEventListener("click",()=>{const r=b.dataset.raison;
      count("avis-raison-"+r,"Raison du non ("+raisons[r]+")");
      const vit=r==="trop-rapide"&&(sp=>sp?`<span class="aastuce">Astuce : cliquez sur « ${sp.textContent} » dans la barre pour ralentir l’animation.</span>`:"")(document.getElementById("speed"));
      done("non",vit);}));
    const f=a.querySelector("button");if(f)f.focus();};
  if(st[path])done(st[path]);
  a.querySelectorAll("[data-avis]").forEach(b=>b.addEventListener("click",()=>{const v=b.dataset.avis;
    count("avis-"+v,"Avis "+v);save(v);
    if(v==="non")ask();else done(v);}));
})();

/* ---------- lecture à voix haute des étapes (voix de l'appareil, sans service extérieur) ---------- */
window.cpcSayText=function(html){
  let t=String(html).replace(/<[^>]+>/g," ").replace(/&nbsp;| | /g," ").replace(/&amp;/g,"&").replace(/&lt;/g,"<").replace(/&gt;/g,">");
  t=t.replace(/›/g,", puis ").replace(/\bCtrl\b/g,"Contrôle").replace(/\bMaj\b/g,"Majuscule").replace(/\bSuppr\b/g,"Supprimer")
   .replace(/(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)/g,"de $1 à $2")
   .replace(/\b([A-Z]{2,})\.([A-Z])/g,"$1 point $2").replace(/\b([A-Z]{2,})\.([A-Z])/g,"$1 point $2")
   .replace(/(^|[\s(«])=(?=[A-Z$\d(])/g,"$1égal ").replace(/(^|\s)=(?=\s|$)/g,"$1égal")
   .replace(/>=/g," supérieur ou égal à ").replace(/<=/g," inférieur ou égal à ").replace(/<>/g," différent de ")
   .replace(/(\S)\s?>\s?(\d)/g,"$1 supérieur à $2").replace(/(\S)\s?<\s?(\d)/g,"$1 inférieur à $2")
   .replace(/(\S);(?=\S)/g,"$1 point-virgule ").replace(/\s*\+\s*/g," plus ").replace(/(\S)\*(\S)/g,"$1 fois $2").replace(/×/g," fois ")
   .replace(/([A-Z]\$?\d+|\))\/(?=\$?[A-Z(])/g,"$1 divisé par ")
   .replace(/\$/g," dollar ").replace(/([A-Z.]+)\(/g,"$1, ").replace(/[()"]/g," ").replace(/\s{2,}/g," ").trim();
  return t;
};
(function(){
  const S=window.speechSynthesis;let voice=null,on=false;
  try{on=localStorage.getItem("cpc-voix")==="1";}catch(e){}
  const pick=()=>{if(!S)return;const v=S.getVoices().filter(x=>/^fr/i.test(x.lang));
    voice=v.find(x=>x.localService&&/fr-FR/i.test(x.lang))||v.find(x=>x.localService)||null;
    const b=document.getElementById("voice");if(b){b.hidden=!voice;paint();}};
  const paint=()=>{const b=document.getElementById("voice");if(!b)return;b.classList.toggle("on",on);
    b.setAttribute("aria-pressed",on?"true":"false");b.setAttribute("aria-label",on?"Couper la lecture à voix haute":"Lire les étapes à voix haute");
    b.innerHTML=on?'<svg viewBox="0 0 16 16"><path d="M2 6h3l4-3v10L5 10H2z"/><path d="M11 5.5a3.5 3.5 0 0 1 0 5M12.8 3.6a6 6 0 0 1 0 8.8" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>':'<svg viewBox="0 0 16 16"><path d="M2 6h3l4-3v10L5 10H2z"/><path d="M11 6l4 4M15 6l-4 4" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>';};
  window.cpcSay=function(html){
    if(!S||!voice||!on)return Promise.resolve();
    S.cancel();const t=window.cpcSayText(html);if(!t)return Promise.resolve();
    return new Promise(res=>{const u=new SpeechSynthesisUtterance(t);u.voice=voice;u.lang=voice.lang;u.rate=SPD<1?0.9:SPD>1?1.2:1;
      const done=()=>{clearTimeout(k);res();};const k=setTimeout(done,2500+t.length*110);u.onend=done;u.onerror=done;S.speak(u);});
  };
  window.cpcSayStop=()=>{if(S)S.cancel();};
  window.cpcVoiceOn=()=>on&&!!voice;
  const b=document.getElementById("voice");
  if(b){b.addEventListener("click",()=>{on=!on;try{localStorage.setItem("cpc-voix",on?"1":"0");}catch(e){}paint();
      if(on){const tx=document.getElementById("text");if(tx)window.cpcSay(tx.innerHTML);}else window.cpcSayStop();
      try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"voix-"+(on?"oui":"non"),title:"Lecture à voix haute",event:true});}catch(e){}});}
  if(S){pick();if(S.addEventListener)S.addEventListener("voiceschanged",pick);else S.onvoiceschanged=pick;}
  addEventListener("pagehide",()=>{if(S)S.cancel();});
})();

/* bouton de vitesse dans la barre des leçons */
(function(){const b=document.getElementById("speed");if(!b)return;
  const L={0.75:["0,75×","lente"],1:["1×","normale"],1.5:["1,5×","rapide"]};
  const paint=()=>{b.textContent=L[SPD][0];b.setAttribute("aria-label","Vitesse "+L[SPD][1]+" : cliquer pour changer");b.title="Vitesse "+L[SPD][1];b.classList.toggle("on",SPD!==1);};
  paint();b.addEventListener("click",()=>{const n=SPD===1?1.5:SPD===1.5?0.75:1;setSpd(n);try{localStorage.setItem("cpc-vitesse",String(n));}catch(e){}paint();});})();

/* accessibilité : le lien « version texte » ouvre et atteint le résumé écrit des étapes */
document.addEventListener("click",e=>{const a=e.target.closest("[data-open-text]");if(!a)return;const d=document.getElementById("etapes-texte");if(!d)return;e.preventDefault();d.open=true;const s=d.querySelector("summary");s.focus();d.scrollIntoView({block:"start"});});

/* accessibilité : texte plus grand et plus espacé, mémorisé dans le navigateur */
(function(){const b=document.getElementById("lisible");if(!b)return;
  const set=()=>{const on=root.dataset.lisible==="1";b.setAttribute("aria-pressed",on?"true":"false");b.classList.toggle("on",on);};
  b.onclick=()=>{const on=root.dataset.lisible!=="1";if(on)root.dataset.lisible="1";else delete root.dataset.lisible;
    try{localStorage.setItem("cpc-lisible",on?"1":"0");}catch(e){}set();
    try{if(on&&window.goatcounter&&goatcounter.count)goatcounter.count({path:"lisible-oui",title:"Texte agrandi",event:true});}catch(e){}};
  set();})();

/* ---------- recherche tolérante : synonymes, mots dans le désordre, petites fautes ---------- */
(function(){
  const SYN=[["sommaire","table des matieres","tdm"],["pourcentage","pourcent","%"],["recherchev","recherche v","vlookup"],["recherchex","recherche x","xlookup"],
    ["tableau croise dynamique","tcd","pivot"],["mail","email","e-mail","courriel"],["page blanche","page vide"],["numeroter les pages","numero de page","pagination"],
    ["graphique","diagramme","courbe","histogramme","camembert"],["somme","additionner","addition","total"],["capture d'ecran","capture","screenshot","impr ecran"],
    ["reference absolue","dollar","figer une cellule","$"],["liste deroulante","menu deroulant","validation des donnees"],["doublon","doublons","en double"],
    ["trier","tri","classer","ordre alphabetique"],["filtre","filtrer"],["interligne","espacement","interlignage"],["note de bas de page","notes de bas de page"],
    ["bibliographie","citation","sources"],["page de garde","couverture"],["en-tete","entete","en tete"],["mise en forme conditionnelle","mfc","couleur automatique"],
    ["aujourdhui","aujourd'hui","date du jour"],["age","datedif"],["compresser","zip"],["mot de passe","mdp"],["pdf","exporter"],["diapositive","slide","diapo"],
    ["si","condition","if"],["moyenne","average"],["nb.si","compter","countif"],["raccourci","raccourcis","touche"]];
  const STOP=new Set(["le","la","les","de","du","des","un","une","en","et","ou","a","au","aux","dans","sur","pour","avec","sans","comment","faire","mettre","je","on","d","l","excel","word","powerpoint"]);
  const lev=(a,b)=>{if(Math.abs(a.length-b.length)>2)return 9;const d=[...Array(b.length+1).keys()];for(let i=1;i<=a.length;i++){let p=d[0];d[0]=i;for(let j=1;j<=b.length;j++){const t=d[j];d[j]=Math.min(d[j]+1,d[j-1]+1,p+(a[i-1]===b[j-1]?0:1));p=t;}}return d[b.length];};
  const alts=q=>{const out=new Set([q]),Q=" "+q+" ";SYN.forEach(g=>g.forEach(v=>{if(Q.includes(" "+v+" "))g.forEach(w=>{if(w!==v)out.add((Q.replace(" "+v+" "," "+w+" ")).trim());});}));return[...out];};
  const toks=q=>{const t=q.split(/[\s'’]+/).filter(x=>x&&!STOP.has(x));return t.length?t:q.split(/\s+/).filter(Boolean);};
  const wordOk=(w,s,words)=>{if(w.length<=2)return words.includes(w);if(s.includes(w))return true;if(w.length<5)return false;const m=w.length>=8?2:1;return words.some(x=>Math.abs(x.length-w.length)<=m&&lev(w,x)<=m);};
  window.cpcMatch=function(qraw,s){const q=norm(qraw.trim());if(!q)return true;const sc=s.replace(/\s+/g,""),words=s.split(/[^a-z0-9%$.]+/).filter(Boolean);
    return alts(q).some(a=>sc.includes(a.replace(/\s+/g,""))||toks(a).every(w=>wordOk(w,s,words)));};
  /* pertinence : le titre compte plus que la description */
  window.cpcScore=function(qraw,s,title){const q=norm(qraw.trim());if(!q)return 0;const t=norm(title||""),tc=t.replace(/[\s.]+/g,""),tw=t.split(/[^a-z0-9%$.]+/).filter(Boolean);let best=0;
    alts(q).forEach((a,i)=>{const ac=a.replace(/[\s.]+/g,""),tk=toks(a);let sc=0;
      if(t===a||tc===ac)sc=1000;else if(t.startsWith(a)||tc.startsWith(ac))sc=600;else if(t.includes(a)||tc.includes(ac))sc=400;
      else if(tk.every(w=>wordOk(w,t,tw)))sc=200;else if(window.cpcMatch(a,s))sc=50;
      if(i>0)sc*=.9;best=Math.max(best,sc);});return best;};
  /* recherches sans résultat : comptées dans GoatCounter (texte cherché seulement, sans cookie) */
  const done=new Set();let tm;
  window.cpcSearchLog=function(qraw,n,where){clearTimeout(tm);const q=norm(qraw.trim()).replace(/\s+/g," ");if(n||q.length<3)return;
    tm=setTimeout(()=>{if(done.has(q))return;done.add(q);
      try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"recherche-vide/"+where+"/"+encodeURIComponent(q.slice(0,60)),title:"Recherche sans résultat ("+where+") : "+q.slice(0,60),event:true});}catch(e){}},1500);};
})();

/* ---------- « Mes leçons » : favoris gardés dans le navigateur ---------- */
(function(){
  const KEY="cpc-favoris",get=()=>{try{return JSON.parse(localStorage.getItem(KEY)||"[]");}catch(e){return[];}},put=v=>{try{localStorage.setItem(KEY,JSON.stringify(v));}catch(e){}};
  window.cpcFavs=get;
  document.querySelectorAll("[data-fav]").forEach(b=>{
    const k=b.dataset.fav,paint=()=>{const on=get().some(f=>f.k===k);b.setAttribute("aria-pressed",on);b.querySelector(".fv-i").textContent=on?"★":"☆";b.querySelector(".fv-t").textContent=on?"Dans Mes leçons":"Garder dans Mes leçons";};
    paint();
    b.addEventListener("click",()=>{let v=get();const on=v.some(f=>f.k===k);
      if(on)v=v.filter(f=>f.k!==k);else{v.unshift({k,t:b.dataset.t,sw:b.dataset.sw});v=v.slice(0,30);
        try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"favori-ajout/"+k,title:"Ajout à Mes leçons : "+b.dataset.t,event:true});}catch(e){}}
      put(v);paint();});
  });
})();

/* ---------- « Demander une leçon » : texte cherché ajouté au titre, clic compté ---------- */
(function(){document.addEventListener("click",function(e){const a=e.target.closest&&e.target.closest("a[data-ask]");if(!a)return;
  const q=document.getElementById("q");if(a.hasAttribute("data-ask-q")&&q&&q.value.trim())a.href=a.dataset.base+encodeURIComponent(q.value.trim().slice(0,80));
  try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:"demande-lecon/"+a.dataset.ask,title:"Demande de leçon ("+a.dataset.ask+")",event:true});}catch(x){}});})();

/* ---------- site installable : script, bouton « Installer l'application », comptage dans GoatCounter ---------- */
(function(){const cnt=(p,t)=>{try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:p,title:t,event:true});}catch(e){}};
  const m=document.querySelector('link[rel="manifest"]');
  if("serviceWorker" in navigator&&m)navigator.serviceWorker.register(m.href.replace("manifest.webmanifest","sw.js")).catch(function(){});
  if(matchMedia("(display-mode: standalone)").matches||navigator.standalone===true){
    try{if(!sessionStorage.getItem("cpc-app")){sessionStorage.setItem("cpc-app","1");cnt("app-ouverte","Ouverture depuis l'application installée");}}catch(e){}
    return;}
  let ev=null,ready=null;const ua=navigator.userAgent;
  addEventListener("beforeinstallprompt",function(e){e.preventDefault();ev=e;if(ready)ready();});
  function init(){const a=document.querySelector("[data-install]"),h=document.querySelector(".inst-hint");if(!a)return;
    ready=function(){a.hidden=false;};if(ev)ready();
    addEventListener("appinstalled",function(){a.hidden=true;if(h)h.hidden=true;cnt("app-installee","Application installée");});
    if(/iphone|ipad|ipod/i.test(ua)&&/safari/i.test(ua)&&!/crios|fxios|edgios/i.test(ua))a.hidden=false;
    a.addEventListener("click",function(e){e.preventDefault();
      if(ev){cnt("installer-clic/navigateur","Clic sur Installer l'application");ev.prompt();ev=null;}
      else if(h){cnt("installer-clic/iphone","Clic sur Installer l'application (iPhone)");h.hidden=!h.hidden;}});}
  if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",init);else init();
})();

/* ---------- téléphone : au premier clic sur Lecture, la fenêtre de la leçon et sa phrase entrent dans l'écran ---------- */
(function(){const b=document.getElementById("play"),w=document.querySelector(".win");if(!b||!w)return;let done=false;
  b.addEventListener("click",function(){if(done||!matchMedia("(max-width:640px)").matches)return;done=true;
    const r=w.getBoundingClientRect();if(r.bottom>innerHeight+2){const d=Math.min(r.bottom-innerHeight+8,r.top-4);if(d>0)scrollBy({top:d,behavior:matchMedia("(prefers-reduced-motion: reduce)").matches?"auto":"smooth"});}},true);})();
