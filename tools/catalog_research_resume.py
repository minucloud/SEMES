"""Resume evidence collection without treating a budget or HTTP failure as closure."""
import concurrent.futures
from collections import deque,Counter
from pathlib import Path
import json,re,sys
from urllib.parse import urldefrag
sys.path.insert(0,str(Path(__file__).resolve().parent))
import catalog_research_scan as scan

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
done={r['url'] for r in records}
queue=deque((u,'TARGETED_REVIEW',0) for u in EXTRA if u not in done)
queue.extend(sorted(a['pending'],key=lambda x:(not ('.pdf' in x[0].lower()),x[2])))
seen=done|{i[0] for i in queue};deferred=[]
# Restrict collection to public product/document links; raw recommendations remain unapproved.
with concurrent.futures.ThreadPoolExecutor(max_workers=5) as ex:
 while queue and len(records)-old<900:
  batch=[queue.popleft() for _ in range(min(10,len(queue),900-(len(records)-old)))]
  results=list(ex.map(lambda item:scan.download(item[0],out),batch))
  for (url,parent,depth),r in zip(batch,results):
   r.update(parent=parent,depth=depth,seed_part_ids=[]);records.append(r)
   if r['status']=='HTML_FETCHED':
    for link in r.get('links',[]):
     u=urldefrag(link['url'])[0]
     if u in seen:continue
     seen.add(u)
     if depth<8:queue.append((u,r['id'],depth+1))
     else:deferred.append((u,r['id'],depth+1))
  a.update(records=records,pending=list(queue)+deferred,limit=old+900,global_closure='OPEN',approval='NONE_RESEARCH_ONLY',resume_from_run=51280242735)
  (out/'index.json').write_text(json.dumps(a,ensure_ascii=False,indent=2))
  print('total',len(records),'new',len(records)-old,'pending',len(queue)+len(deferred),flush=True)
print(json.dumps({'statuses':dict(Counter(r['status'] for r in records)),'pending':len(queue)+len(deferred),'global_closure':'OPEN'}))
