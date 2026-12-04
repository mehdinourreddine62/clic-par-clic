# Vérifie les liens internes de toutes les pages générées (et le sitemap) : python3 outils/verifier_liens.py, après node build.mjs.
# Les liens externes sont seulement comptés. Un lien « '+r+e(f.k)+'/ » est un faux positif (gabarit JavaScript des favoris).
import os,re,html,urllib.parse,collections,json
os.chdir(os.path.join(os.path.dirname(os.path.abspath(__file__)),'..'))
SITE=json.load(open('site.json'))['url']
skip={'node_modules','.git','content','src','outils'}
pages=[]
for d,ds,fs in os.walk('.'):
    ds[:]=[x for x in ds if x not in skip]
    for f in fs:
        if f.endswith('.html'): pages.append(os.path.join(d,f)[2:])
ids_cache={}
def ids(p):
    if p not in ids_cache:
        s=open(p,encoding='utf-8').read()
        ids_cache[p]=set(re.findall(r'\sid="([^"]+)"',s))
    return ids_cache[p]
bad=collections.defaultdict(list);ext=collections.Counter();n=0
for p in pages:
    s=open(p,encoding='utf-8').read()
    base=re.search(r'<base href="([^"]+)"',s)
    for attr,u in re.findall(r'\s(href|src)="([^"]*)"',s):
        u=html.unescape(u)
        if not u or u.startswith(('mailto:','tel:','javascript:','data:')): continue
        n+=1
        if u.startswith(SITE): u='/'+u[len(SITE):]; root=True
        elif re.match(r'https?://',u): ext[urllib.parse.urlparse(u).netloc]+=1; continue
        else: root=False
        path,_,frag=u.partition('#');path=path.split('?')[0]
        if base and not root: cur=''
        if root: tgt=path.lstrip('/')
        elif path=='': tgt=p
        else: tgt=os.path.normpath(os.path.join('' if base else os.path.dirname(p),path))
        if path=='' and not frag: continue
        if os.path.isdir(tgt) or tgt.endswith('/') or tgt in ('.',''): tgt=os.path.join(tgt,'index.html')
        tgt=os.path.normpath(tgt)
        if not os.path.exists(tgt): bad[(u,'manquant')].append(p); continue
        if frag and tgt.endswith('.html') and frag not in ids(tgt) and not frag.startswith(('theme-','routes')): bad[(u,'ancre')].append(p)
sm=re.findall(r'<loc>([^<]+)</loc>',open('sitemap.xml').read())
smbad=[u for u in sm if not os.path.exists(os.path.join(u[len(SITE):],'index.html') if u.endswith('/') else u[len(SITE):])]
print('pages',len(pages),'liens',n,'cassés',len(bad),'sitemap',len(sm),'sitemap cassés',len(smbad))
for (u,k),ps in sorted(bad.items())[:40]: print(k,u,'←',len(ps),ps[:2])
print('externes',ext.most_common(30))
