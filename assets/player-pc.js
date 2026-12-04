/* Lecteur animé des leçons « Bases de l'informatique » : bureau Windows, Word, explorateur de fichiers, navigateur, Gmail.
   Les fonctions communes (ruban, menus, fenêtres, curseur, enchaînement) viennent du lecteur PowerPoint. */
const APPS={
 word:{nom:"Word",tabs:["Fichier","Accueil","Insertion","Mise en page"],rib:{
   "Fichier":[["Fichier",["Nouveau","Ouvrir","Enregistrer","Enregistrer sous","Imprimer","Exporter"]]],
   "Accueil":[["Presse-papiers",["Coller","Couper","Copier"]],["Police",["G","I","S","Taille"]],["Paragraphe",["Puces","Aligner"]]],
   "Insertion":[["Illustrations",["Images","Formes"]],["Texte",["Zone de texte"]]],
   "Mise en page":[["Mise en page",["Marges","Orientation"]]]}},
 explorateur:{nom:"Explorateur de fichiers",tabs:["Explorateur de fichiers"],rib:{
   "Explorateur de fichiers":[["Créer",["Nouveau"]],["Presse-papiers",["Couper","Copier","Coller"]],["Organiser",["Renommer","Supprimer"]],["Compressé",["Extraire tout"]],["Affichage",["Trier","Afficher"]]]}},
 navigateur:{nom:"Chrome"},
 drive:{nom:"Google Drive"},
 onedrive:{nom:"OneDrive"},
 bureau:{nom:"Bureau"},
 assist:{nom:"Ancrage"},
 gmail:{nom:"Gmail"},
 zotero:{nom:"Zotero"},
 forms:{nom:"Google Forms"},
 fenetre:{nom:"Application"},
 telephone:{nom:"Téléphone"}
};
let W_TABS=[],W_RIB={},W_DEF="Accueil";
let cur=null,idx=0,playing=false,running=false,token=0,curDefs={},curSuivi=false;
function clone0(o){return JSON.parse(JSON.stringify(o));}
const reduce=matchMedia("(prefers-reduced-motion: reduce)").matches;
const clone=clone0;

/* ---------- état de l'écran après l'étape i ---------- */
function stateAt(i){
  const d=cur.doc,st={app:d.app||"word",titre:d.titre||"Document1",texte:clone(d.texte||[]),chemin:clone(d.chemin||["Ce PC","Documents"]),fichiers:clone(d.fichiers||[]),
    web:clone(d.web||null),mails:clone(d.mails||[]),compose:d.compose?clone(d.compose):null,envoyes:0,
    zot:clone(d.zotero||{collections:[],items:[]}),fo:clone(d.forms||{titre:"Formulaire sans titre",desc:"",questions:[],onglet:"questions",params:[],resume:[]}),fen:clone(d.fen||{}),tel:d.tel||"",recherche:"",lecture:null,gvue:"boite",sig:d.sig||"",capture:"",alttab:false,split:null,cache:false,edit:""};
  for(let n=0;n<=i;n++){const s=cur.s[n];
    if(s.app)st.app=s.app;
    if(s.titre)st.titre=s.titre;
    if(s.texte)st.texte=clone(s.texte);
    if(s.web)st.web=clone(s.web);
    if(s.chemin)st.chemin=clone(s.chemin);
    if(s.fichiers)st.fichiers=clone(s.fichiers);
    (s.fichierAjout||[]).forEach(f=>st.fichiers.push(clone(f)));
    if(s.mail===null)st.compose=null;
    else if(s.mail)st.compose=s.mail.nouveau?{a:"",objet:"",corps:"",pj:[],...clone(s.mail)}:{...(st.compose||{a:"",objet:"",corps:"",pj:[]}),...clone(s.mail)};
    if(s.envoye){st.compose=null;st.envoyes++;}
    if(s.recherche!==undefined)st.recherche=s.recherche;
    if(s.lecture!==undefined)st.lecture=s.lecture;
    if(s.gvue)st.gvue=s.gvue;
    if(s.sig!==undefined)st.sig=s.sig;
    if(s.fen)Object.assign(st.fen,clone(s.fen));
    if(s.tel!==undefined)st.tel=s.tel;
    if(s.fo){const f=st.fo,o=s.fo;
      ["onglet","titre","desc","sel","reponses","accepte","sheets"].forEach(k=>{if(o[k]!==undefined)f[k]=clone(o[k]);});
      if(o.envoi!==undefined)f.envoi=clone(o.envoi);
      (o.qAjout||[]).forEach(q=>f.questions.push(clone(q)));
      Object.entries(o.qModif||{}).forEach(([id,v])=>{const q=f.questions.find(x=>x.id===id);if(q)Object.assign(q,clone(v));});
      Object.entries(o.params||{}).forEach(([id,v])=>{const x=f.params.find(y=>y.id===id);if(x)x.val=v;});}
    if(s.zot){const z=st.zot,o=s.zot;
      if(o.cur!==undefined)z.cur=o.cur;if(o.sel!==undefined)z.sel=o.sel;if(o.filtre!==undefined)z.filtre=o.filtre;
      (o.collAjout||[]).forEach(c=>z.collections.push(clone(c)));
      (o.ajout||[]).forEach(x=>z.items.push(clone(x)));
      Object.entries(o.modif||{}).forEach(([id,v])=>{const x=z.items.find(y=>y.id===id);if(x)Object.assign(x,clone(v));});
      if(o.ranger)o.ranger.items.forEach(id=>{const x=z.items.find(y=>y.id===id);if(x){x.coll=x.coll||[];if(!x.coll.includes(o.ranger.coll))x.coll.push(o.ranger.coll);}});}
    (s.sync?Object.entries(s.sync):[]).forEach(([id,v])=>{const f=st.fichiers.find(x=>x.id===id);if(f)f.sync=v;});
    (s.partage?Object.entries(s.partage):[]).forEach(([id,v])=>{const f=st.fichiers.find(x=>x.id===id);if(f)f.type=v;});
    (s.renomme?Object.entries(s.renomme):[]).forEach(([id,nom])=>{const f=st.fichiers.find(x=>x.id===id);if(f)f.nom=nom;});
    ls(s.fichierSuppr).forEach(id=>{st.fichiers=st.fichiers.filter(x=>x.id!==id);});
    if(s.edit!==undefined)st.edit=s.edit;
    st.capture=s.capture||"";st.alttab=!!s.alttab;
    if(s.split!==undefined)st.split=s.split;
    if(s.cache!==undefined)st.cache=!!s.cache;
  }
  return st;
}

/* ---------- rendu ---------- */
const FICO={dossier:"📁",docx:"W",pdf:"PDF",xlsx:"X",pptx:"P",zip:"ZIP",jpg:"IMG",exe:"EXE",csv:"CSV"};
const fico=t=>`<span class="pcfi pcfi-${t}" aria-hidden="true">${FICO[t]||"•"}</span>`;
const CLOUD='<svg viewBox="0 0 16 12" width="14" height="11"><path d="M4.5 11h7.3a3.2 3.2 0 0 0 .4-6.4A4.3 4.3 0 0 0 4 4.2 3.4 3.4 0 0 0 4.5 11z" fill="none" stroke="currentColor" stroke-width="1.4"/></svg>';
const SYNC={nuage:"Disponible en ligne",local:"Disponible sur cet appareil",toujours:"Toujours disponible sur cet appareil"};
const BAR=[["explorateur","📁","Explorateur de fichiers"],["navigateur","🌐","Chrome"],["word","W","Word"]],ZBAR=["zotero","Z","Zotero"];
const FTYPE={choix:"Choix multiples",cases:"Cases à cocher",liste:"Liste déroulante",echelle:"Échelle linéaire",courte:"Réponse courte",longue:"Paragraphe"};
function formsWin(st){const f=st.fo,on=f.onglet||"questions",n=f.reponses||0;
  const opt=q=>q.type==="courte"||q.type==="longue"?`<div class="fq-ph">${q.type==="courte"?"Texte de réponse courte":"Texte de réponse longue"}</div>${q.valid?`<div class="fq-val" data-e="f-valid-${q.id}">✓ Validation : ${esc(q.valid)}</div>`:""}`
    :q.type==="echelle"?`<div class="fq-sc"><small>${esc(q.min||"")}</small>${(q.options||[]).map(o=>`<span>${esc(o)}</span>`).join("")}<small>${esc(q.max||"")}</small></div>`
    :`<ul class="fq-op">${(q.options||[]).map((o,k)=>`<li>${q.type==="cases"?"☐":q.type==="liste"?(k+1)+".":"○"} ${esc(o)}${q.aller&&q.aller[o]?`<em data-e="f-aller-${q.id}-${k}">→ ${esc(q.aller[o])}</em>`:""}</li>`).join("")}</ul>`;
  const card=q=>q.type==="section"?`<div class="fsec" data-e="f-q-${q.id}"><span>Après la section 1</span><b>${esc(q.q)}</b></div>`
    :`<div class="fq${f.sel===q.id?" on":""}" data-e="f-q-${q.id}"><div class="fq-h"><b>${esc(q.q)}${q.obl?' <i class="fq-star">*</i>':""}</b><span class="fq-t" data-e="f-type-${q.id}">${FTYPE[q.type]||""} ▾</span></div>${opt(q)}<div class="fq-f"><span data-e="f-obl-${q.id}" class="fq-obl${q.obl?" on":""}">Obligatoire <i></i></span><span data-e="f-plus-${q.id}">⋮</span></div></div>`;
  let body;
  if(on==="reponses")body=`<div class="fcol"><div class="fmc fr-h"><b>${n} réponse${n>1?"s":""}</b><span class="fr-b" data-e="f-sheets">${f.sheets?"Afficher dans Sheets":"Associer à Sheets"}</span><span data-e="f-rmenu">⋮</span><div class="fr-acc" data-e="f-accepte"><span>${f.accepte===false?"N'accepte pas les réponses":"Accepter les réponses"}</span><i class="fq-obl${f.accepte===false?"":" on"}"><i></i></i></div></div><div data-pv="f-resume">${(f.resume||[]).map(r=>{const t=r.data.reduce((a,b)=>a+b[1],0)||1;return`<div class="fmc fr-q" data-e="f-r-${r.id}"><b>${esc(r.q)}</b><small>${t} réponses</small>${r.data.map(([l,v])=>`<div class="fr-bar"><span>${esc(l)}</span><i style="width:${Math.round(v/t*100)}%"></i><em>${v} (${Math.round(v/t*1000)/10} %)</em></div>`).join("")}</div>`;}).join("")}</div></div>`;
  else if(on==="parametres")body=`<div class="fcol"><div class="fmc fset" data-pv="f-params"><b>Réponses</b>${f.params.map(x=>`<div class="fset-r" data-e="f-param-${x.id}"><span>${esc(x.label)}${x.aide?`<small>${esc(x.aide)}</small>`:""}</span><em${x.val==="Désactivé"?' class="off"':""}>${esc(x.val)}</em></div>`).join("")}</div></div>`;
  else body=`<div class="fcol" data-pv="f-questions"><div class="fmc ft"><b data-e="f-titre">${esc(f.titre)}</b><p data-e="f-desc">${esc(f.desc||"Description du formulaire")}</p></div>${f.questions.map(card).join("")}</div><div class="ftool"><span data-e="f-ajout" title="Ajouter une question">⊕</span><span title="Importer des questions">⇥</span><span title="Ajouter un titre">Tт</span><span data-e="f-section" title="Ajouter une section">▭</span></div>`;
  const e=f.envoi;
  return`<div class="pcwin pc-web pc-forms"><div class="pcbrowser"><span class="pctab">${esc(f.titre)} – Google Forms</span><div class="pcurl">docs.google.com/forms/d/1FAIpQL…/edit</div></div>
  <div class="fhead"><span class="fico">≡</span><b>${esc(f.titre)}</b><span class="fsend" data-e="f-envoyer">Envoyer</span></div>
  <div class="ftabs">${[["questions","Questions"],["reponses","Réponses"+(n?` <i>${n}</i>`:"")],["parametres","Paramètres"]].map(([k,l])=>`<span data-e="f-tab-${k}"${on===k?' class="on"':""}>${l}</span>`).join("")}</div>
  <div class="fbody" tabindex="0" aria-label="Formulaire">${body}</div>${e?`<div class="fenv" data-pv="f-envoi"><b>Envoyer le formulaire</b><div class="fenv-t"><span>✉</span><span class="on">🔗</span><span>&lt;&gt;</span></div><small>Lien</small><div class="fenv-l">${esc(e.lien)}</div><div class="fenv-b"><span data-e="f-raccourcir">${e.court?"☑":"☐"} Raccourcir l'URL</span><span class="fenv-c" data-e="f-copier">Copier</span></div></div>`:""}</div>`;}
const ZTYPE={livre:["Livre","📘"],web:["Page web","🌐"],article:["Article","📰"]};
function zotWin(st){const z=st.zot,cur=z.cur||"",sel=z.sel,flt=z.filtre||"",inC=it=>!cur||(it.coll||[]).includes(cur);
  const items=z.items.filter(it=>inC(it)&&(!flt||(it.tags||[]).includes(flt))),tags=[...new Set(z.items.filter(inC).flatMap(it=>it.tags||[]))].sort((a,b)=>a.localeCompare(b,"fr")),it=z.items.find(x=>x.id===sel),cn=z.collections.find(c=>c.id===cur);
  const f=(l,v)=>v?`<div class="zf"><small>${l}</small><span>${esc(v)}</span></div>`:"";
  return`<div class="pcwin pc-zot"><div class="pctitle"><span class="pcapp pcapp-z">Z</span><b>Zotero</b></div>
  <div class="zbar"><span class="zbtn" data-e="z-ident" title="Ajouter un document par son identifiant">✨ Ajouter par identifiant</span><span class="zsearch">🔍 ${esc(cn?cn.nom:"Ma bibliothèque")}</span></div>
  <div class="zbody${it?" zhas":""}"><div class="zcol"><ul data-pv="z-coll"><li class="${cur?"":"on"}" data-e="z-coll-lib">📚 Ma bibliothèque</li>${z.collections.map(c=>`<li class="${cur===c.id?"on":""}" data-e="z-coll-${c.id}">📁 ${esc(c.nom)}</li>`).join("")}</ul>
  <div class="ztags" data-pv="z-tags"><small>Étiquettes</small>${tags.map(t=>`<span class="ztag${flt===t?" on":""}" data-e="z-tag-${esc(t)}">${esc(t)}</span>`).join("")||"<i>Aucune</i>"}</div></div>
  <div class="zlist" data-pv="z-liste"><div class="zrow zhead"><span>Titre</span><span>Auteur</span><span>Année</span></div>${items.map(x=>`<div class="zrow${sel===x.id?" psel":""}" data-e="z-item-${x.id}"><span class="zt">${(ZTYPE[x.type]||["",""])[1]} ${esc(x.titre)}</span><span>${esc(x.auteur||"")}</span><span>${esc(x.annee||"")}</span></div>`).join("")||`<p class="pcvide">Aucun document ici.</p>`}</div>
  <div class="zinfo" data-pv="z-fiche">${it?`<b class="zh">${esc(it.titre)}</b>${f("Type",(ZTYPE[it.type]||[""])[0])}${f("Auteur",it.auteur)}${f("Date",it.annee)}${f(it.type==="livre"?"Éditeur":it.type==="web"?"Site":"Revue",it.source)}${f("ISBN",it.isbn)}${f("Adresse",it.url)}<div class="zf"><small>Étiquettes</small><span data-e="z-etiquettes">${(it.tags||[]).map(t=>`<i class="ztag">${esc(t)}</i>`).join(" ")||"—"}</span></div>`:`<p class="pcvide">Sélectionnez un document pour voir sa fiche.</p>`}</div></div></div>`;}
function listHtml(st,sel){return st.fichiers.map(f=>`<div class="pcrow${sel.has(f.id)?" psel":""}" data-e="${f.id}">${fico(f.t)}<span class="pcn${st.edit===f.id?" pcedit":""}">${esc(f.nom)}${f.sync?`<i class="pcsync pcs-${f.sync}" title="${SYNC[f.sync]}" aria-hidden="true">${f.sync==="nuage"?CLOUD:"✓"}</i>`:""}</span><span>${esc(f.date||"")}</span><span>${esc(f.type||"")}</span></div>`).join("")||`<p class="pcvide">Ce dossier est vide.</p>`;}
function winOf(st,s,app){
  const sel=new Set(ls(s.sel));
  if(app==="word")return`<div class="pcwin pc-word"><div class="pctitle" data-pv="titre"><span class="pcapp pcapp-w">W</span><b>${esc(st.titre)} – Word</b></div><div class="pcwbody"><div class="pcpage" data-pv="page">${st.texte.map((p,k)=>typeof p==="object"?`<div class="pccap" data-e="img-capture"><span>Capture d'écran</span></div>`:`<p class="${k?"":"pch"}">${esc(p)}</p>`).join("")}</div></div></div>`;
  if(app==="zotero")return zotWin(st);
  if(app==="forms")return formsWin(st);
  if(app==="fenetre"){const f=st.fen;return`<div class="pcwin pc-fen"><div class="pctitle"><span class="pcapp" style="background:${f.bg||"#555"};color:#fff">${esc(f.ico||"•")}</span><b data-pv="titre">${esc(f.titre||"")}</b></div><div class="fenbar" data-pv="barre">${(f.barre||[]).map(([id,l])=>`<span data-e="${id}">${esc(l)}</span>`).join("")}</div><div class="fenbody" data-pv="page">${f.html||""}</div></div>`;}
  if(app==="telephone")return`<div class="pcphone"><div class="pcph-in" data-pv="tel">${st.tel}</div></div>`;
  if(app==="explorateur"){
    const places=["Accueil",...(cur.doc.onedrive?["OneDrive - Personnel"]:[]),"Bureau","Documents","Téléchargements","Images","Ce PC","Clé USB (E:)","Corbeille"];
    return`<div class="pcwin pc-explo"><div class="pctitle"><span class="pcapp">📁</span><b>${esc(st.chemin[st.chemin.length-1])}</b></div>
    <div class="pcaddr"><span data-pv="chemin">${st.chemin.map(esc).join(" › ")}</span><span class="pcxs" data-e="x-recherche">🔍 ${st.recherche?esc(st.recherche):"Rechercher"}</span></div>
    <div class="pcxbody"><ul class="pcnav">${places.map(p=>`<li data-b="nav-${p}"${st.chemin.includes(p)?' class="on"':""}>${esc(p)}</li>`).join("")}</ul>
    <div class="pclist" data-pv="liste"><div class="pcrow pchead"><span>Nom</span><span>Modifié le</span><span>Type</span></div>${listHtml(st,sel)}</div></div></div>`;}
  if(app==="navigateur"){const w=st.web||{};
    return`<div class="pcwin pc-web"><div class="pcbrowser"><span class="pctab">${esc(w.onglet||"Nouvel onglet")}</span><div class="pcurl" data-pv="url">${esc(w.url||"")}</div>${w.connecteur?`<span class="zconn" data-e="z-connecteur" title="Zotero Connector">${w.connecteur==="livre"?"📘":w.connecteur==="web"?"🌐":w.connecteur==="article"?"📰":"Z"}</span>`:""}</div>${w.popup?`<div class="zpop" data-pv="z-pop"><b>${esc(w.popup[0])}</b><span>${esc(w.popup[1]||"")}</span></div>`:""}<div class="pcwebpage" data-pv="page">${w.html||""}</div></div>`;}
  if(app==="drive")return`<div class="pcwin pc-web pc-gmail"><div class="pcbrowser"><span class="pctab">Mon Drive – Google Drive</span><div class="pcurl">drive.google.com</div></div>
    <div class="pcg"><div class="pcgside"><span class="pcgnew" data-e="d-nouveau">＋ Nouveau</span><ul><li class="on">Mon Drive</li><li>Partagés avec moi</li><li>Récents</li><li>Corbeille</li></ul></div>
    <div class="pclist" data-pv="liste"><div class="pcrow pchead"><span>Nom</span><span>Modifié le</span><span>Taille</span></div>${listHtml(st,sel)}</div></div></div>`;
  if(app==="onedrive")return`<div class="pcwin pc-web pc-gmail pc-od"><div class="pcbrowser"><span class="pctab">Mes fichiers – OneDrive</span><div class="pcurl">onedrive.live.com</div></div>
    <div class="pcg"><div class="pcgside"><span class="pcgnew" data-e="o-nouveau">＋ Ajouter nouveau</span><ul><li class="on">Mes fichiers</li><li>Récents</li><li>Partagés</li><li>Corbeille</li></ul></div>
    <div class="pclist" data-pv="liste"><div class="pcrow pchead"><span>Nom</span><span>Modifié le</span><span>Partage</span></div>${listHtml(st,sel)}</div></div></div>`;
  if(app==="gmail"){const c=st.compose,L=st.lecture!==null&&st.lecture!==undefined?st.mails[st.lecture]:null;
    let main;
    if(st.gvue==="parametres")main=`<div class="pcgset" data-pv="parametres"><div class="pcgtabs"><b>Général</b><span>Libellés</span><span>Boîte de réception</span><span>Comptes</span></div><div class="pcgsig"><small>Signature</small><span class="pcgbtn" data-e="g-sig-creer">＋ Créer</span><div class="pcgsigt" data-e="g-sig">${esc(st.sig||"Aucune signature").replace(/\n/g,"<br>")}</div><small>Pour les nouveaux e-mails : ${st.sig?"Ma signature":"Aucune signature"}</small></div><span class="pcgsend pcgsave" data-e="g-sig-ok">Enregistrer les modifications</span></div>`;
    else if(L)main=`<div class="pcgread" data-pv="lecture"><p class="pcgsubj">${esc(L.objet)}</p><p class="pcgfrom"><b>${esc(L.de)}</b> <small>${esc(L.adr||"")} · ${esc(L.date||"")}</small></p><p>${esc(L.corps||"").replace(/\n/g,"<br>")}</p>${L.pj?`<div class="pcgpj">📎 ${esc(L.pj)}</div>`:""}<div class="pcgacts"><span data-e="g-repondre">↩ Répondre</span><span data-e="g-tous">↩↩ Répondre à tous</span><span data-e="g-transferer">↪ Transférer</span></div></div>`;
    else main=`<div class="pcglist" data-pv="liste">${st.mails.map((m,k)=>`<div class="pcgm${m.lu?"":" nonlu"}" data-e="mail-${k}"><b>${esc(m.de)}</b><span>${esc(m.objet)}</span><small>${esc(m.date||"")}</small></div>`).join("")}</div>`;
    return`<div class="pcwin pc-web pc-gmail"><div class="pcbrowser"><span class="pctab">Gmail</span><div class="pcurl">mail.google.com</div><span class="pcgear" data-e="g-param" title="Paramètres">⚙</span></div>
    <div class="pcg"><div class="pcgside"><span class="pcgnew" data-e="g-nouveau">✎ Nouveau message</span><ul><li class="on">Boîte de réception</li><li>Messages envoyés${st.envoyes?` <b>${st.envoyes}</b>`:""}</li><li>Brouillons</li><li>Corbeille</li></ul></div>${main}</div>
    ${c?`<div class="pcgcomp" data-pv="compose"><div class="pcgct">${esc(c.titre||"Nouveau message")}</div><div class="pcgf" data-e="g-a"><small>À</small>${esc(c.a||"")}</div>${c.cc!==undefined?`<div class="pcgf" data-e="g-cc"><small>Cc</small>${esc(c.cc)}</div>`:""}<div class="pcgf" data-e="g-objet"><small>Objet</small>${esc(c.objet||"")}</div><div class="pcgbody" data-e="g-corps">${esc(c.corps||"").replace(/\n/g,"<br>")}${st.sig&&c.sig!==false?`<div class="pcgsigc">--<br>${esc(st.sig).replace(/\n/g,"<br>")}</div>`:""}${c.cite?`<div class="pcgcite">${esc(c.cite).replace(/\n/g,"<br>")}</div>`:""}</div>${(c.pj||[]).map(p=>`<div class="pcgpj" data-e="g-fichier">📎 ${esc(p)}</div>`).join("")}<div class="pcgbar"><span class="pcgsend" data-e="g-envoyer">Envoyer</span><span class="pcgclip" data-e="g-pj" title="Joindre des fichiers">📎</span></div></div>`:""}</div>`;}
  if(app==="assist")return`<div class="pcwin pcassist" data-pv="assist"><p>Choisissez la fenêtre à placer ici</p><div>${["navigateur","explorateur"].map(a=>`<span data-e="assist-${a}"><b>${esc(APPS[a].nom)}</b></span>`).join("")}</div></div>`;
  if(app==="bureau")return`<div class="pcbureau" data-pv="bureau">${["Corbeille","Documents","Rapport de stage - Lea Martin.docx"].map(n=>`<span class="pcbi">${n==="Corbeille"?"🗑":n==="Documents"?"📁":"📄"}<small>${esc(n)}</small></span>`).join("")}</div>`;
  return"";
}
function winHtml(st,s){
  let h=st.split?`<div class="pcsplit">${st.split.map(a=>winOf(st,s,a)).join("")}</div>`:st.cache?winOf(st,s,"bureau"):winOf(st,s,st.app);
  if(st.alttab){const apps=st.split||[st.app,...["word","navigateur","explorateur"].filter(a=>a!==st.app)];h+=`<div class="pcalt" data-pv="alttab">${[...new Set(apps)].map((a,k)=>`<span class="${k===1?"on":""}"><b>${esc(APPS[a].nom)}</b></span>`).join("")}</div>`;}
  if(st.capture)h+=`<div class="pcshot" data-pv="capture"><div class="pcshotbar">▭ Rectangle · ⛶ Fenêtre · 🖵 Plein écran</div>${st.capture==="zone"?`<div class="pcshotsel"></div>`:""}</div>`;
  return h;
}
function renderDoc(st,s,prev){
  const A=APPS[st.split?st.split[0]:st.app]||{},doc=$("#wdoc"),nav=$("#wnav");
  if(A.tabs){if(W_TABS!==A.tabs){W_TABS=A.tabs;W_RIB=A.rib;W_DEF=A.tabs.includes("Accueil")?"Accueil":A.tabs[0];$("#ribpanel").dataset.tab="";}}
  nav.hidden=true;
  const full=!A.tabs||!!st.split||st.cache,stg=$(".wstage"),rw=$("#ribwrap");rw.style.visibility=full?"hidden":"";stg.style.marginTop="";stg.style.height="";
  if(full){const h=rw.offsetHeight,b0=stg.offsetHeight;stg.style.marginTop=-h+"px";stg.style.height=b0+h+"px";}
  doc.className="wdoc pcdesk";
  doc.innerHTML=winHtml(st,s);
  if(prev){const was=winHtml(prev,{sel:""});
    doc.querySelectorAll("[data-e],[data-pv]").forEach(e=>{const k=e.dataset.e?`data-e="${e.dataset.e}"`:`data-pv="${e.dataset.pv}"`;const i=was.indexOf(k);
      if(prev.app!==st.app)return;if(i<0){e.classList.add("pop");return;}});
    if(prev.titre!==st.titre){const t=doc.querySelector('[data-pv="titre"]');if(t)t.classList.add("pop");}
    if(JSON.stringify(prev.chemin)!==JSON.stringify(st.chemin)){const t=doc.querySelector('[data-pv="chemin"]');if(t)t.classList.add("pop");}
    if(prev.compose&&st.compose){["a","objet","corps"].forEach(k=>{if(prev.compose[k]!==st.compose[k]){const t=doc.querySelector(`[data-e="g-${k==="corps"?"corps":k}"]`);if(t)t.classList.add("pop");}});}
  }
  $("#wstatus").innerHTML=`<span class="pcstart" data-b="demarrer" aria-label="Démarrer">⊞</span><span class="pcsearch">Rechercher</span>${(cur.doc.zotero?[...BAR,ZBAR]:BAR).map(([a,i,n])=>`<span class="pctask${st.app===a||(a==="navigateur"&&["gmail","drive","onedrive","forms"].includes(st.app))?" on":""}" data-b="tache-${a}" title="${n}">${i}</span>`).join("")}${cur.doc.onedrive?`<span class="pctask pcod" data-b="tache-onedrive" title="OneDrive">${CLOUD}</span>`:""}<span class="pcclock">14:35</span>`;
  const ts=$(".wstage");let to=document.getElementById("wtoast");if(s.toast){if(!to){to=document.createElement("div");to.id="wtoast";to.className="wtoast";ts.appendChild(to);}to.textContent=s.toast;to.hidden=false;to.classList.remove("in");void to.offsetWidth;to.classList.add("in");}else if(to)to.hidden=true;
}

/* ---------- menu contextuel et fenêtre de dialogue ---------- */
function layer(id,cls,parent){let e=document.getElementById(id);if(!e){e=document.createElement("div");e.id=id;e.className=cls;e.hidden=true;$(parent).appendChild(e);}return e;}
function showCtx(s,anchor){const m=layer("wctx","wctx",".wword"),c=s.ctx,win=$(".wword");m.classList.remove("wg");
  m.innerHTML=c.items.map((t,k)=>`<span data-k="${k}">${esc(t)}</span>`).join("");m.hidden=false;
  const r=(anchor||win).getBoundingClientRect(),o=win.getBoundingClientRect();
  m.style.left=Math.max(4,Math.min(r.left-o.left,o.width-m.offsetWidth-4))+"px";m.style.top=(r.bottom-o.top+2)+"px";return m;}
function showGrid(s,anchor){const m=layer("wctx","wctx",".wword"),win=$(".wword");
  let h="";for(let r=1;r<=6;r++)for(let c=1;c<=8;c++)h+=`<i data-c="${c}-${r}"></i>`;
  m.innerHTML=`<small>Insérer un tableau</small><div class="wgrid">${h}</div>`;m.hidden=false;m.classList.add("wg");
  const r=(anchor||win).getBoundingClientRect(),o=win.getBoundingClientRect();
  m.style.left=Math.max(4,Math.min(r.left-o.left,o.width-m.offsetWidth-4))+"px";m.style.top=(r.bottom-o.top+2)+"px";return m;}
function hideCtx(){const m=document.getElementById("wctx");if(m)m.hidden=true;}
function showDlg(d,base,folded){const g=layer("wdlg","wdlg",".wstage"),n=d.lignes.length,pl=d.plus||0;
  const rows=d.lignes.map(([l,v],k)=>{const ob=base&&base.lignes,b=ob&&ob.find(x=>x[0]===l),old=d.lignes[k][2];const val=base&&(d.hot||[]).includes(k)&&!folded?(b?b[1]:old!==undefined?old:v):v;
    return`<div class="dl-r${folded&&k>=n-pl?" dl-more":""}" data-r="${k}"${folded&&k>=n-pl?" hidden":""}><span>${esc(l)}</span><b>${esc(val)}</b></div>`;}).join("");
  const ap=d.apercu?`<div class="dl-ap">${(base&&base.apercu?base.apercu:d.apercu).map(([l,t])=>`<div class="dl-a${l}">${esc(t)}</div>`).join("")}</div>`:"";
  g.innerHTML=`<div class="dl-box"><div class="dl-t">${esc(d.titre)}</div><div class="dl-c">${rows}${ap}</div><div class="dl-b">${pl?`<span class="dl-plus">${folded?"Plus &gt;&gt;":"&lt;&lt; Moins"}</span><i></i>`:""}<span class="dl-ok">${esc(d.okLabel||"OK")}</span><span>Annuler</span></div></div>`;g.hidden=false;return g;}
function setRow(d,k){const r=$(`#wdlg .dl-r[data-r="${k}"] b`);if(r){r.textContent=d.lignes[k][1];r.classList.remove("pop");void r.offsetWidth;r.classList.add("pop");}}
function setApercu(d){const a=$("#wdlg .dl-ap");if(a&&d.apercu)a.innerHTML=d.apercu.map(([l,t])=>`<div class="dl-a${l}">${esc(t)}</div>`).join("");}
function hideDlg(){const g=document.getElementById("wdlg");if(g)g.hidden=true;}
function ribbon(s,press){
  const rb=$("#ribbon"),pn=$("#ribpanel"),tab=s.tab||W_DEF;
  if(s.menu)rb.innerHTML=`<span class="tab cur">${esc(tab)}</span><span class="path">${s.menu}${s.rule?` &nbsp;<code>${esc(s.rule)}</code>`:""}</span>`;
  else{const tabs=W_TABS.includes(tab)?W_TABS:[...W_TABS,tab];rb.innerHTML=tabs.map(t=>`<span class="tab${t===tab?" cur":""}">${t}</span>`).join("");const ct=rb.querySelector(".tab.cur");if(ct)reveal(ct);}
  pn.hidden=false;
  if(pn.dataset.tab!==tab){pn.dataset.tab=tab;pn.scrollLeft=0;
    pn.innerHTML=(W_RIB[tab]||[]).map(([g,bs])=>`<div class="rg" data-g="${esc(g)}"><div class="rbs">${bs.map(b=>`<span class="rb${g==="Styles"?" wsty wsty-"+b.replace(/ /g,""):""}" data-b="${esc(b)}">${esc(b)}</span>`).join("")}</div><small>${esc(g)}</small></div>`).join("");}
  pn.querySelectorAll(".wsty").forEach(b=>{const k=b.dataset.b.replace(/ /g,"").toLowerCase(),d=curDefs[k];if(d&&d.couleur)b.style.color=d.couleur;});
  pn.querySelectorAll('.rb[data-b="Suivi des modifications"]').forEach(b=>b.classList.toggle("on",curSuivi));
  pn.querySelectorAll(".rb").forEach(b=>{const hot=!!s.btn&&b===btnEl(s.btn,s.groupe);b.classList.toggle("hot",hot);b.classList.remove("press");
    if(hot){const br=b.getBoundingClientRect(),pr=pn.getBoundingClientRect();if(press){}else if(br.right>pr.right-4)pn.scrollLeft+=br.right-pr.right+8;else if(br.left<pr.left+4)pn.scrollLeft-=pr.left-br.left+8;if(press){void b.offsetWidth;b.classList.add("press");}}});
}
function keysFx(s){const k=$("#keys");if(s.keys){k.innerHTML=s.keys.split(" + ").map(x=>`<kbd>${esc(x)}</kbd>`).join(" + ");k.hidden=false;k.classList.remove("in");void k.offsetWidth;k.classList.add("in");}else k.hidden=true;}
/* ---------- curseur : position calculée après défilement, dans le repère de la fenêtre ---------- */
function reveal(el){
  const sc=el.closest&&el.closest(".fbody,.zlist,.pclist,.pcwebpage,.pcglist");
  if(sc&&sc!==el){const r0=el.getBoundingClientRect(),d0=sc.getBoundingClientRect();if(r0.bottom>d0.bottom-12)sc.scrollTop+=Math.min(r0.bottom-d0.bottom+24,r0.top-d0.top-12);else if(r0.top<d0.top+8)sc.scrollTop-=d0.top+8-r0.top;}
  const box=["#wnav","#wdoc","#ribbon","#ribpanel"].map(q=>$(q)).find(b=>b&&b.contains(el));if(!box)return;
  const r=el.getBoundingClientRect(),d=box.getBoundingClientRect(),m=box.id==="wdoc"?16:8;
  if(r.left<d.left+m)box.scrollLeft-=d.left+m-r.left;
  else if(r.right>d.right-m)box.scrollLeft+=r.right-d.right+m;
  if(box.id==="wdoc"||box.id==="wnav"){
    if(r.top<d.top+40)box.scrollTop-=d.top+40-r.top;
    else if(r.bottom>d.bottom-40)box.scrollTop+=r.bottom-d.bottom+40;
  }
}
function cursorTo(el,where){
  const c=$("#wcursor"),win=$(".wword");if(!el||!c)return false;
  reveal(el);
  const r=el.getBoundingClientRect(),o=win.getBoundingClientRect();
  const x=where==="coin"?r.right-3:where==="center"?r.left+r.width/2:r.left+Math.min(r.width*.3,60),y=where==="coin"?r.bottom-3:r.top+r.height*.6;
  c.style.left=Math.max(4,Math.min(x-o.left,o.width-24))+"px";c.style.top=Math.max(4,Math.min(y-o.top,o.height-28))+"px";return true;
}
const tabEl=t=>[...document.querySelectorAll("#ribbon .tab")].find(x=>x.textContent===t);
const btnEl=(b,g)=>{const all=[...document.querySelectorAll("#ribpanel .rb")].filter(x=>x.dataset.b===b);return all.find(x=>g&&x.closest(".rg").dataset.g===g)||all[0];};
const targetEl=s=>{const id=s.at||ls(s.sel)[0];if(!id)return null;if(id==="statut")return $("#wstatus");return $(`#wdoc [data-e="${id}"]`)||$(`#wnav [data-b="${id}"]`)||$(`[data-b="${id}"]`);};
function clickFx(){const c=$("#wcursor");c.classList.remove("click");void c.offsetWidth;c.classList.add("click");}

/* ---------- interface ---------- */
function ui(s,i){
  const n=cur.s.length,tx=$("#text");
  tx.innerHTML=s.t;tx.classList.remove("in");void tx.offsetWidth;tx.classList.add("in");
  $("#count").textContent=`${i+1} / ${n}`;
  $("#prev").disabled=i===0;$("#next").disabled=i===n-1;
  $("#progress").innerHTML=cur.s.map((_,k)=>`<button class="seg ${k<i?"done":""} ${k===i?"cur":""}" data-i="${k}" aria-label="Aller à l'étape ${k+1}"></button>`).join("");
  $("#progress").querySelectorAll(".seg").forEach(b=>b.onclick=()=>{playing=false;go(+b.dataset.i,true);});
  if(window.cpcSay)window.cpcSpeech=window.cpcSay(s.t);
  const nl=$("#nextLesson");if(nl)nl.classList.toggle("hl",i===n-1);const sb=$("#sharebox");if(sb)sb.classList.toggle("hl",i===n-1);
  if(i===n-1)markSeen(cur.id);
  updatePlay();
}
function showStatic(i){
  token++;running=false;idx=i;const s=cur.s[i];
  renderDoc(stateAt(i),s,null);ribbon(s,false);keysFx(s);ui(s,i);$("#wcursor").classList.remove("on");
  hideCtx();if(s.dialog&&!s.dialog.ok){showDlg(s.dialog);(s.dialog.hot||[]).forEach(k=>{const r=$(`#wdlg .dl-r[data-r="${k}"]`);if(r)r.classList.add("hot");});}else hideDlg();
  voirFx(s);const el=targetEl(s);if(el)reveal(el);selFx(s);spotFx(s);
}
function spotEl(k){if(!k)return null;if(k==="onglets")return $("#ribbon");if(k==="ruban")return $("#ribpanel");if(k==="doc")return $("#wdoc");if(k==="statut")return $("#wstatus");if(k==="nav"||k==="miniatures")return $("#wnav");if(k.startsWith("pv:"))return $(`[data-pv="${k.slice(3)}"]`);if(k.startsWith("groupe:"))return $(`#ribpanel .rg[data-g="${k.slice(7)}"]`);if(k.startsWith("onglet:"))return tabEl(k.slice(7));return null;}
function spotFx(s){document.querySelectorAll(".wspot").forEach(e=>e.classList.remove("wspot"));const e=spotEl(s.spot);if(e){if(e.closest("#ribpanel")||e.closest("#ribbon"))reveal(e);e.classList.add("wspot");}return e;}
function selFx(s){const id=s.fo&&s.fo.sel;const e=id&&$(`[data-e="f-q-${id}"]`);if(e)reveal(e);}
function voirFx(s){if(s.voir){const v=$(`[data-b="${s.voir}"]`);if(v)reveal(v);}}
async function animate(i){
  if(reduce){showStatic(i);if(playing){const run=token;await wait(3200);if(run!==token)return;if(i<cur.s.length-1)animate(i+1);else{playing=false;updatePlay();}}return;}
  const run=++token,s=cur.s[i],ok=()=>run===token,prev=stateAt(i-1),fin=stateAt(i); /* i = 0 : état de départ du document */
  const prevTab=i>0?(cur.s[i-1].tab||W_DEF):W_DEF,tab=s.tab||W_DEF;
  running=true;idx=i;
  const pd=i>0&&cur.s[i-1].dialog&&!cur.s[i-1].dialog.ok?cur.s[i-1].dialog:null,keep=pd&&s.dialog&&pd.titre===s.dialog.titre;
  renderDoc(prev||fin,keep?{sel:cur.s[i-1].sel}:i>0?{sel:""}:s,null);ribbon(keep?{...cur.s[i-1],btn:null}:{tab:prevTab},false);keysFx({});ui(s,i);hideCtx();
  if(keep)showDlg(s.dialog,pd);else hideDlg();
  voirFx(s);const cu=$("#wcursor");cu.classList.add("on");
  await wait(80);if(!ok())return;
  /* 1. le curseur va sur le texte et le sélectionne */
  const el=keep?null:targetEl(s);
  if(el){cursorTo(el);await wait(560);if(!ok())return;clickFx();
    ls(s.sel).forEach(id=>{const b=$(`[data-b="${id}"]`);if(b)b.classList.add("wsel");});await wait(500);if(!ok())return;}
  /* 2. il clique sur l'onglet, puis sur le bouton du ruban */
  if(tab!==prevTab&&!s.menu&&!keep){const t=tabEl(tab);if(t){cursorTo(t,"center");await wait(520);if(!ok())return;clickFx();}}
  if((s.menu||tab!==prevTab)&&!keep){ribbon(s,false);await wait(380);if(!ok())return;}
  if(s.btn&&!keep){const b=btnEl(s.btn,s.groupe);if(b){cursorTo(b,"center");await wait(520);if(!ok())return;clickFx();}ribbon(s,true);await wait(450);if(!ok())return;}
  if(s.keys){keysFx(s);await wait(500);if(!ok())return;}
  /* menu contextuel : le curseur choisit une commande */
  if(s.grille){const g=showGrid(s,btnEl(s.btn,s.groupe));await wait(350);if(!ok())return;const[c,r]=s.grille;
    const cell=g.querySelector(`[data-c="${c}-${r}"]`);if(cell){cursorTo(cell,"center");await wait(600);if(!ok())return;
      g.querySelectorAll("i").forEach(x=>{const[a,b]=x.dataset.c.split("-").map(Number);x.classList.toggle("on",a<=c&&b<=r);});g.querySelector("small").textContent=`Tableau ${c} x ${r}`;await wait(450);if(!ok())return;clickFx();await wait(300);if(!ok())return;}
    hideCtx();}
  if(s.poignee){const e=targetEl(s),im=e&&e.querySelector(".pimg");if(im){cursorTo(im,"coin");await wait(600);if(!ok())return;clickFx();
      const c=$("#wcursor");c.style.left=(parseFloat(c.style.left)-60)+"px";c.style.top=(parseFloat(c.style.top)-36)+"px";await wait(650);if(!ok())return;}}
  if(s.ctx){const m=showCtx(s,btnEl(s.btn,s.groupe)||targetEl(s));await wait(350);if(!ok())return;
    const it=m.querySelector(`[data-k="${s.ctx.hot||0}"]`);if(it){cursorTo(it,"center");await wait(560);if(!ok())return;it.classList.add("on");clickFx();await wait(350);if(!ok())return;}
    hideCtx();}
  /* fenêtre de dialogue : chaque réglage, puis OK */
  if(s.dialog){const d=s.dialog;if(!keep){showDlg(d,"avant",!!d.plus);await wait(500);if(!ok())return;}
    if(!keep&&d.plus){const b=$("#wdlg .dl-plus");if(b){cursorTo(b,"center");await wait(560);if(!ok())return;clickFx();b.innerHTML="&lt;&lt; Moins";
      document.querySelectorAll("#wdlg .dl-more").forEach(r=>{r.hidden=false;r.classList.add("hot");});await wait(500);if(!ok())return;}}
    for(const k of d.hot||[]){const r=$(`#wdlg .dl-r[data-r="${k}"]`);if(!r)continue;cursorTo(r.querySelector("b"),"center");await wait(560);if(!ok())return;clickFx();r.classList.add("hot");setRow(d,k);await wait(450);if(!ok())return;}
    if(keep)setApercu(d);
    if(d.ok){const b=$("#wdlg .dl-ok");if(b){await wait(250);cursorTo(b,"center");await wait(560);if(!ok())return;clickFx();b.classList.add("on");await wait(300);if(!ok())return;}hideDlg();}
  }
  if(s.ensuite){const e=$(`[data-b="${s.ensuite}"]`);if(e){cursorTo(e);await wait(600);if(!ok())return;clickFx();await wait(300);if(!ok())return;}}
  /* 3. le document change, le changement est surligné */
  renderDoc(fin,s,prev);ribbon(s,false);keysFx(s);
  if(s.dialog&&!s.dialog.ok){(s.dialog.hot||[]).forEach(k=>{const r=$(`#wdlg .dl-r[data-r="${k}"]`);if(r)r.classList.add("hot");});}
  {const sp=spotFx(s);if(sp&&!targetEl(s)&&!s.btn){cursorTo(sp,"center");}}
  const el2=targetEl(s);if(el2&&!s.btn&&!s.dialog){cursorTo(el2);}else if(el2)reveal(el2);selFx(s);
  await wait(900);if(!ok())return;
  cu.classList.remove("on");running=false;updatePlay();
  if(playing){
    const words=s.t.replace(/<[^>]+>/g,"").split(/\s+/).length;
    await Promise.all([wait(Math.max(1900,words*290)),window.cpcSpeech]);if(!ok())return;if(window.cpcVoiceOn&&window.cpcVoiceOn()){await wait(400);if(!ok())return;}
    if(i<cur.s.length-1)animate(i+1);else{playing=false;updatePlay();}
  }
}
function go(i,anim){if(!cur||i<0||i>=cur.s.length)return;anim?animate(i):showStatic(i);}
const ICON_PLAY='<svg viewBox="0 0 16 16"><path d="M4.5 2.5v11l9-5.5z"/></svg>',ICON_PAUSE='<svg viewBox="0 0 16 16"><path d="M4 2.5h3v11H4zm5 0h3v11H9z"/></svg>',ICON_RE='<svg viewBox="0 0 16 16"><path d="M8 2a6 6 0 1 0 6 6h-1.6A4.4 4.4 0 1 1 8 3.6V6l3.5-3L8 0z"/></svg>';
function updatePlay(){
  if(!cur)return;const b=$("#play"),last=idx===cur.s.length-1;
  b.innerHTML=playing?ICON_PAUSE:last&&!running?ICON_RE:ICON_PLAY;
  b.setAttribute("aria-label",playing?"Pause":last&&!running?"Revoir depuis le début":"Lecture");
}
function togglePlay(){
  if(playing){playing=false;showStatic(idx);return;}
  playing=true;
  if(running){updatePlay();return;}
  animate(idx===cur.s.length-1?0:idx+1);
}
$("#play").onclick=togglePlay;
$("#prev").onclick=()=>{playing=false;go(idx-1,false);};
$("#next").onclick=()=>{playing=false;go(idx+1,true);};
document.addEventListener("keydown",e=>{
  if(!cur||e.target.closest("input,textarea")||e.metaKey||e.ctrlKey||e.altKey)return;
  if(e.key==="ArrowRight"){playing=false;go(idx+1,true);}
  else if(e.key==="ArrowLeft"){playing=false;go(idx-1,false);}
  else if(e.key===" "&&!e.target.closest("button,a,summary")){e.preventDefault();togglePlay();}
});

/* ---------- démarrage ---------- */
(function(){
  const el=document.getElementById("lesson-data");if(!el)return;
  cur=JSON.parse(el.textContent);
  animate(0);
  const pid=new URLSearchParams(location.search).get("parcours"),P=(cur.parcours||[]).find(x=>x.id===pid);
  if(P){const i=P.l.findIndex(x=>x[0]===cur.id),nx=P.l[i+1],b=$("#pband");
    b.innerHTML=`<a class="pb-t" href="../parcours/${P.id}/"><small>Parcours guidé · leçon ${i+1} sur ${P.l.length}</small><b>${esc(P.t)}</b></a>${nx?`<a class="pb-n" href="../${nx[0]}/?parcours=${P.id}"><small>Suivante dans le parcours →</small><b>${esc(nx[1])}</b></a>`:`<a class="pb-n" href="../parcours/${P.id}/"><small>Dernière leçon</small><b>Revenir au parcours</b></a>`}`;
    b.hidden=false;const nl=$("#nextLesson");if(nl)nl.removeAttribute("id");if(nx)b.querySelector(".pb-n").id="nextLesson";}
})();
