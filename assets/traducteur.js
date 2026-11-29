/* Traducteur de formules Excel anglais ↔ français, entièrement dans le navigateur (rien n'est envoyé).
   Données : window.CPC_TRAD = {pairs:[[fr,en,idLeçon|null],…]} écrites par build.mjs. */
(function(){
const D=window.CPC_TRAD||{pairs:[]};
const EN2FR=new Map(),FR2EN=new Map(),LES=new Map();
D.pairs.forEach(([fr,en,l])=>{EN2FR.set(en.toUpperCase(),fr);FR2EN.set(fr.toUpperCase(),en);if(l)LES.set(fr,l);});
const ERR={en:["#N/A","#VALUE!","#REF!","#NAME?","#DIV/0!","#NUM!","#NULL!","#SPILL!","#CALC!"],
           fr:["#N/A","#VALEUR!","#REF!","#NOM?","#DIV/0!","#NOMBRE!","#NUL!","#PROPAGATION!","#CALC!"]};
const STRUCT={en:["#All","#Data","#Headers","#Totals","#This Row"],fr:["#Tout","#Données","#En-têtes","#Totaux","#Cette ligne"]};
const ID=/^[A-Za-z_\\$À-ſ][A-Za-z0-9_.$À-ſ]*/;

/* codes de format de TEXTE / TEXT */
function fmt(str,from,notes){
  if(str.length<2||str[str.length-1]!=='"')return str;
  const s=str.slice(1,-1);
  if(from==="en"){
    if(!/^[#0?.,%\s dDmMyYhHsS:\/\-€$]*$/.test(s)){if(/[dy]/i.test(s))notes.add("format");return str;}
    const t=s.replace(/[yYdD.,]/g,c=>({y:"a",Y:"A",d:"j",D:"J",".":",",",":" "})[c]);
    if(t!==s)notes.add("formatOk");return `"${t}"`;}
  if(!/^[#0?.,%\s aAjJmMhHsS:\/\-€$]*$/.test(s)){if(/[aj]/i.test(s))notes.add("format");return str;}
  const t=s.replace(/([#0]) (?=[#0])/g,"$1\u0001").replace(/[aAjJ,]/g,c=>({a:"y",A:"Y",j:"d",J:"D",",":"."})[c]).replace(/\u0001/g,",");
  if(t!==s)notes.add("formatOk");return `"${t}"`;}

/* références structurées : Tableau1[[#En-têtes];[Ventes]] */
function structured(g,from){
  const to=from==="en"?"fr":"en";
  STRUCT[from].forEach((w,k)=>{g=g.replace(new RegExp(w.replace(/[-#]/g,"\\$&"),"gi"),STRUCT[to][k]);});
  return g.replace(/\]\s*[,;]\s*\[/g,from==="en"?"];[":"],[");}

function translate(src,from){
  const to=from==="en"?"fr":"en",sepIn=from==="en"?",":";",sepOut=to==="en"?",":";";
  const MAP=from==="en"?EN2FR:FR2EN,num=from==="en"?/^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/:/^(\d+(,\d*)?|,\d+)([eE][+-]?\d+)?/;
  let out="",i=0;const n=src.length,fns=[],unknown=[],notes=new Set(),stack=[];
  while(i<n){const c=src[i],rest=src.slice(i);
    if(c==='"'){let j=i+1;while(j<n){if(src[j]==='"'){if(src[j+1]==='"'){j+=2;continue;}break;}j++;}
      let str=src.slice(i,j+1);const top=stack[stack.length-1];
      if(top&&top.fr==="TEXTE"&&top.arg===1)str=fmt(str,from,notes);
      out+=str;i=j+1;continue;}
    if(c==="'"){let j=i+1;while(j<n){if(src[j]==="'"){if(src[j+1]==="'"){j+=2;continue;}break;}j++;}out+=src.slice(i,j+1);i=j+1;continue;}
    if(c==="{"){const j=src.indexOf("}",i);const e=j<0?n:j+1;out+=src.slice(i,e);i=e;notes.add("matrice");continue;}
    if(c==="["){let d=0,j=i;for(;j<n;j++){if(src[j]==="[")d++;else if(src[j]==="]"){d--;if(!d)break;}}out+=structured(src.slice(i,j+1),from);i=j+1;continue;}
    if(c==="#"){const k=ERR[from].findIndex(e=>src.substr(i,e.length).toUpperCase()===e);
      if(k>=0){out+=ERR[to][k];i+=ERR[from][k].length;continue;}out+=c;i++;continue;}
    let m=rest.match(num);
    if(m&&!/[A-Za-z_$]/.test(src[i-1]||"")){out+=from==="en"?m[0].replace(".",","):m[0].replace(",",".");i+=m[0].length;continue;}
    m=rest.match(ID);
    if(m&&!/[0-9]/.test(src[i-1]||"")){const w=m[0],after=src[i+w.length];i+=w.length;
      if(after==="("){let name=w;if(/^_xl(fn|ws)\./i.test(name)){name=name.replace(/^_xl(fn|ws)\./i,"");notes.add("xlfn");}
        const tr=MAP.get(name.toUpperCase());
        if(tr){out+=tr;const fr=from==="en"?tr:name.toUpperCase();fns.push(fr);stack.push({fr,arg:0});}
        else{out+=name;unknown.push(name.toUpperCase());stack.push({fr:null,arg:0});}
        out+="(";i++;continue;}
      const U=w.toUpperCase();
      if(from==="en"&&(U==="TRUE"||U==="FALSE")){out+=U==="TRUE"?"VRAI":"FAUX";continue;}
      if(from==="fr"&&(U==="VRAI"||U==="FAUX")){out+=U==="VRAI"?"TRUE":"FALSE";continue;}
      if(after==="!"&&from==="en"&&/^Sheet\d+$/i.test(w)){out+=w.replace(/^Sheet/i,"Feuil");notes.add("feuille");continue;}
      if(after==="!"&&from==="fr"&&/^Feuil\d+$/i.test(w)){out+=w.replace(/^Feuil/i,"Sheet");notes.add("feuille");continue;}
      if(after==="["&&from==="en"&&/^Table\d+$/i.test(w)){out+=w.replace(/^Table/i,"Tableau");continue;}
      if(after==="["&&from==="fr"&&/^Tableau\d+$/i.test(w)){out+=w.replace(/^Tableau/i,"Table");continue;}
      out+=w;continue;}
    if(c==="("){stack.push({fr:null,arg:0});out+=c;i++;continue;}
    if(c===")"){stack.pop();out+=c;i++;continue;}
    if(c===sepIn){const top=stack[stack.length-1];if(top)top.arg++;out+=sepOut;i++;continue;}
    out+=c;i++;}
  return{out,fns:[...new Set(fns)],unknown:[...new Set(unknown)],notes};}

/* sens probable : noms propres à une langue, sinon le séparateur ; */
function detect(src){let en=0,fr=0;const s=src.replace(/"(?:[^"]|"")*"?/g,"");
  (s.match(/[A-Za-z_.À-ſ]+(?=\()/g)||[]).forEach(w=>{w=w.replace(/^_xl(fn|ws)\./i,"").toUpperCase();
    const e=EN2FR.has(w),f=FR2EN.has(w);if(e&&!f)en++;if(f&&!e)fr++;});
  if(en!==fr)return en>fr?"en":"fr";
  if(/\b(VRAI|FAUX)\b/i.test(s))return"fr";if(/\b(TRUE|FALSE)\b/i.test(s))return"en";
  return s.includes(";")?"fr":"en";}

window.cpcTraduire=translate;window.cpcSens=detect;

const box=document.getElementById("tsrc");if(!box)return;
const res=document.getElementById("tout"),info=document.getElementById("tinfo"),copy=document.getElementById("tcopy"),
      chips=[...document.querySelectorAll("[data-sens]")],lab=document.getElementById("tlab");
let sens="en",manuel=false,compte=false,tm;
const esc=s=>s.replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"})[c]);
const count=(p,t)=>{try{if(window.goatcounter&&goatcounter.count)goatcounter.count({path:p,title:t,event:true});}catch(e){}};
const NOTES={formatOk:"Le format de date ou de nombre de TEXTE a été adapté (aaaa pour l’année, jj pour le jour, virgule décimale).",
  format:"Vérifiez le format entre guillemets de TEXTE : il contient du texte libre, il n’a pas été modifié.",
  matrice:"La constante entre accolades { } a été laissée telle quelle : vérifiez ses séparateurs dans Excel.",
  feuille:"La feuille par défaut s’appelle Feuil1 en français et Sheet1 en anglais : adaptez si votre feuille porte un autre nom.",
  xlfn:"Le préfixe _xlfn. a été retiré : il n’est pas à taper dans Excel."};
function paint(){
  chips.forEach(b=>b.setAttribute("aria-pressed",String(b.dataset.sens===sens)));
  lab.textContent=sens==="en"?"Formule en français":"Formule en anglais";
  const src=box.value.trim();
  if(!src){res.textContent="";info.innerHTML="";copy.disabled=true;return;}
  const r=translate(src,sens);res.textContent=r.out;copy.disabled=false;copy.textContent="Copier";
  const li=[];
  r.fns.forEach(fr=>{const en=FR2EN.get(fr)||fr,l=LES.get(fr);
    li.push(`<li><span class="tpair"><b>${esc(fr)}</b> = <span lang="en">${esc(en)}</span></span>${l?` <a href="../${l}/">Voir la leçon</a>`:""}</li>`);});
  r.unknown.forEach(u=>li.push(`<li class="tunk"><span aria-hidden="true">✗ </span><b>${esc(u)}</b> : fonction non reconnue, laissée telle quelle. Vérifiez son nom dans Excel.</li>`));
  [...r.notes].forEach(k=>li.push(`<li class="tnote">${NOTES[k]}</li>`));
  info.innerHTML=li.length?`<ul>${li.join("")}</ul>`:"";
  if(!compte&&r.fns.length){clearTimeout(tm);tm=setTimeout(()=>{if(compte)return;compte=true;count("traduction-formule","Traduction d’une formule");},1500);}}
box.addEventListener("input",()=>{if(!manuel)sens=detect(box.value);paint();});
chips.forEach(b=>b.addEventListener("click",()=>{manuel=true;sens=b.dataset.sens;paint();}));
copy.addEventListener("click",()=>{const t=res.textContent;
  const ok=()=>{copy.textContent="Copiée ✓";count("traduction-copiee","Formule traduite copiée");};
  if(navigator.clipboard)navigator.clipboard.writeText(t).then(ok,()=>{});});
document.querySelectorAll("[data-ex]").forEach(b=>b.addEventListener("click",()=>{box.value=b.dataset.ex;manuel=false;sens=detect(box.value);paint();box.focus();
  box.scrollIntoView({block:"center",behavior:"smooth"});}));
paint();
})();
