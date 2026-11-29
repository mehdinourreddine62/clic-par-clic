/* « Quelle fonction utiliser ? » : filtre des besoins (recherche tolérante de app.js) */
(function(){
const q=document.getElementById("qfq");if(!q)return;
const cards=[...document.querySelectorAll(".qfc")],secs=[...document.querySelectorAll(".qfg")],none=document.getElementById("qfnone"),nav=document.querySelector(".qfn");
q.addEventListener("input",()=>{const v=q.value.trim();let n=0;
  cards.forEach(c=>{const ok=!v||(window.cpcMatch?cpcMatch(v,c.dataset.s):c.dataset.s.includes(v.toLowerCase()));c.hidden=!ok;if(ok)n++;});
  secs.forEach(s=>s.hidden=!s.querySelector(".qfc:not([hidden])"));
  none.hidden=n>0;nav.hidden=!!v;
  if(v&&window.cpcSearchLog)cpcSearchLog(v,n,"quelle-fonction");});
})();
