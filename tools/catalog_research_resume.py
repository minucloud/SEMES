"""Resume evidence collection without treating a budget or HTTP failure as closure."""
import concurrent.futures
from collections import deque,Counter
from pathlib import Path
import json,re,sys
from urllib.parse import urldefrag
sys.path.insert(0,str(Path(__file__).resolve().parent))
import catalog_research_scan as scan
from catalog_url_audit import url_key, frontier_digest

EXTRA=[
'https://www.amphenol-industrial.de/media/pages/produkte/eco-mate/rt360/endhulse-rt0b12cgns1/6347e8dcb1-1711106755/cdr-c-users-nlang-nextcloud-desktop-amphenol-projekte-website-content-product-documents-data-ecomate-rm-cdr-rt0b-12cg-ns1.pdf',
'https://www.amphenol.co.jp/military/catalog/RT.pdf',
'https://www.jst-mfg.com/product/index.php?series=137&lang=2',
'https://www.jst.co.uk/downloads/series/eJ-PF3_%2819-04-02%29.pdf',
'https://www.phoenixcontact.com/en-us/products/pcb-plug-mstb-25-5-st-508-1757048',
'https://www.phoenixcontact.com/en-us/products/pcb-header-mstba-25-5-g-508-1757271',
'https://www.jst-mfg.com/product/pdf/eng/eJFA-J300.pdf',
]
scan.ALLOWED=(*scan.ALLOWED,'amphenol-industrial.de','amphenol.co.jp','jst.co.uk')
out=Path('research_scan');a=json.loads((out/'index.json').read_text());records=a['records'];old=len(records)
done={url_key(r['url']) for r in records}
frontier=a['pending']
prepared=Path('data/catalog_url_queue.json')
priorities={}
if prepared.is_file():
 clean=json.loads(prepared.read_text(encoding='utf-8'))
 priorities=clean.get('priority_by_url',{})
 if clean.get('original_frontier_sha256')==frontier_digest(frontier):
  original={tuple(r) for r in frontier}; retained={tuple(r) for r in clean['pending']}
  removed=set(clean['removed_duplicate_urls'])
  if not retained<=original or {r[0] for r in original-retained}!=removed:
   raise ValueError('Cleaned queue does not reconcile to original frontier')
  # All removed entries must have an archived matching successful PDF.
  previous_pdf={url_key(r['url']) for r in records if r['status']=='PDF_FETCHED'}
  if not all(url_key(u) in previous_pdf for u in removed):
   raise ValueError('Cleaned queue removed an unverified document')
  frontier=clean['pending']
  a['url_audit_version']=clean['version']
  a['url_audit_removed']=len(removed)
queue=deque();seen=set(done);deferred=[]
def enqueue(url,parent,depth):
 u=urldefrag(url)[0];k=url_key(u)
 if not scan.allowed(u) or k in seen:return
 seen.add(k);queue.append((u,parent,depth))
for u in EXTRA:enqueue(u,'TARGETED_REVIEW',0)
for u,parent,depth in sorted(frontier,key=lambda x:(priorities.get(x[0],3),x[2],x[0])):
 enqueue(u,parent,depth)
# Restrict collection to public product/document links; raw recommendations remain unapproved.
with concurrent.futures.ThreadPoolExecutor(max_workers=5) as ex:
 while queue and len(records)-old<900:
  batch=[queue.popleft() for _ in range(min(10,len(queue),900-(len(records)-old)))]
  results=list(ex.map(lambda item:scan.download(item[0],out),batch))
  for (url,parent,depth),r in zip(batch,results):
   r.update(parent=parent,depth=depth,seed_part_ids=[]);records.append(r)
   if r['status']=='HTML_FETCHED':
    for link in r.get('links',[]):
     u=urldefrag(link['url'])[0];k=url_key(u)
     if not scan.allowed(u) or k in seen:continue
     if depth<8:enqueue(u,r['id'],depth+1)
     else:
      seen.add(k);deferred.append((u,r['id'],depth+1))
  a.update(records=records,pending=list(queue)+deferred,limit=old+900,global_closure='OPEN',approval='NONE_RESEARCH_ONLY',resume_from_run=51280242735)
  (out/'index.json').write_text(json.dumps(a,ensure_ascii=False,indent=2))
  print('total',len(records),'new',len(records)-old,'pending',len(queue)+len(deferred),flush=True)
print(json.dumps({'statuses':dict(Counter(r['status'] for r in records)),'pending':len(queue)+len(deferred),'global_closure':'OPEN'}))
