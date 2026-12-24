"""Collect every audited original target first; preserve failures and newly found leads.

Collection is not compatibility approval. Do not use navigation links as fit evidence.
"""
from __future__ import annotations
import concurrent.futures as cf
from collections import Counter, defaultdict, deque
import hashlib, json, re, sys, threading, time
from pathlib import Path
from urllib.parse import urljoin, urlparse, urldefrag
import requests
from bs4 import BeautifulSoup
import pymupdf
sys.path.insert(0,str(Path(__file__).resolve().parent))
from catalog_url_audit import url_key, frontier_digest
import catalog_research_scan as scan

OUT=Path('research_scan')
SUCCESS={'HTML_FETCHED','PDF_FETCHED'}
guard=threading.Lock()
host_slots=defaultdict(lambda:threading.BoundedSemaphore(2))
next_time={}
blocked_until={}
session_local=threading.local()
def request(url):
    host=urlparse(url).hostname
    with guard:
        now=time.monotonic()
        if blocked_until.get(host,0)>now:
            raise RuntimeError('Host requested backoff; left for retry')
        at=max(now,next_time.get(host,0))
        next_time[host]=at+0.5
    time.sleep(max(0,at-time.monotonic()))
    if not hasattr(session_local,'session'):session_local.session=requests.Session()
    return session_local.session.get(url,timeout=(6,14),headers={'User-Agent':'SEMES-CatalogResearch/1.1 (public manufacturer documentation verification)'},stream=True,allow_redirects=False)

def fetch(item):
    u,parent,depth=item
    r=dict(id=hashlib.sha256(u.encode()).hexdigest()[:16],url=u,parent=parent,depth=depth,seed_part_ids=[],status='ERROR',links=[],fetched_utc=time.strftime('%Y-%m-%dT%H:%M:%SZ',time.gmtime()))
    try:
        with host_slots[urlparse(u).hostname]:
            url=u
            for i in range(6):
                if not scan.allowed(url):raise ValueError('outside approved public manufacturer/document hosts')
                with request(url) as response:
                    r.update(http_status=response.status_code,final_url=response.url)
                    if response.status_code in (301,302,303,307,308):
                        url=urljoin(response.url,response.headers.get('Location',''));continue
                    if response.status_code!=200:
                        r['status']='HTTP_ERROR'
                        if response.status_code==429:
                            retry=response.headers.get('Retry-After','60')
                            with guard:blocked_until[urlparse(url).hostname]=time.monotonic()+max(60,int(retry) if retry.isdigit() else 60)
                        return r
                    parts=[];size=0;started=time.monotonic()
                    for b in response.iter_content(65536):
                        size+=len(b)
                        if size>35_000_000 or time.monotonic()-started>40:raise ValueError('document size/time limit')
                        parts.append(b)
                    data=b''.join(parts);break
            else:raise ValueError('redirect limit')
        rid=r['id'];r.update(sha256=hashlib.sha256(data).hexdigest(),bytes=len(data))
        if data.startswith(b'%PDF'):
            p=OUT/(rid+'.pdf');p.write_bytes(data)
            with pymupdf.open(p) as doc:
                pages=[page.get_text() for page in doc]
            (OUT/(rid+'.txt')).write_text('\n'.join('\n--- PDF PAGE '+str(i+1)+' ---\n'+v for i,v in enumerate(pages)),encoding='utf-8')
            r.update(status='PDF_FETCHED',pages=len(pages),path=p.name)
        elif b'<html' in data[:8192].lower() or b'<!doctype html' in data[:8192].lower():
            soup=BeautifulSoup(data,'lxml')
            text=soup.get_text('\n',strip=True)
            if re.search(r'access denied|just a moment|verify you are human|enable javascript and cookies',text[:1000],re.I):
                r['status']='ACCESS_BLOCKED';return r
            (OUT/(rid+'.html')).write_bytes(data)
            (OUT/(rid+'.txt')).write_text(text,encoding='utf-8')
            r.update(status='HTML_FETCHED',title=soup.title.get_text(' ',strip=True) if soup.title else '',path=rid+'.txt')
            if 'amphenol-sine.com' in u:
                anchors=soup.select('.relatedBlock a[href], a[href*=".pdf"]')
            else:
                anchors=soup.select('a[href*=".pdf"], a[href*="pdf_show.php"]')
            for a in anchors:
                target=urldefrag(urljoin(r['final_url'],a['href']))[0]
                if not scan.allowed(target):continue
                if '.pdf' in target.lower() or re.search(r'_p_\d+\.html$',target):
                    r['links'].append(dict(url=target,label=a.get_text(' ',strip=True),kind='DISCOVERED_CANDIDATE'))
            r['links']=list({x['url']:x for x in r['links']}.values())
        else:r.update(status='UNSUPPORTED_DOCUMENT',content_type='non-PDF/non-HTML')
    except Exception as e:r['error']=str(e)
    return r

def main():
    a=json.loads((OUT/'index.json').read_text(encoding='utf-8'))
    q=json.loads(Path('data/catalog_url_queue.json').read_text(encoding='utf-8'))
    if frontier_digest(a['pending'])!=q['original_frontier_sha256']:raise ValueError('Original queue mismatch')
    old=a['records'];old_count=len(old);original=q['pending'];assert len(original)==586
    orig_set={tuple(v) for v in a['pending']};retained={tuple(v) for v in original}
    if not retained<=orig_set or {v[0] for v in orig_set-retained}!=set(q['removed_duplicate_urls']):raise ValueError('Audit does not reconcile')
    previous_pdf={url_key(r['url']) for r in old if r['status']=='PDF_FETCHED'}
    if not all(url_key(u) in previous_pdf for u in q['removed_duplicate_urls']):raise ValueError('Removed source not archived')
    known={url_key(r['url']) for r in old if r['status'] in SUCCESS}
    seen=known|{url_key(t[0]) for t in original}
    discovered=[];results=[];todo=deque(original);new_seen=set()
    def checkpoint():
        failed=[(r['url'],r['parent'],r['depth']) for r in results if r['status'] not in SUCCESS]
        a.update(records=old+results,pending=list(todo)+failed+discovered,global_closure='OPEN',approval='NONE_RESEARCH_ONLY',pass3_original_count=len(original),pass3_attempted=len(results),pass3_statuses=dict(Counter(r['status'] for r in results)),pass3_new_leads=len(discovered))
        tmp=OUT/'index.tmp';tmp.write_text(json.dumps(a,ensure_ascii=False,indent=2),encoding='utf-8');tmp.replace(OUT/'index.json')
        summary=dict(original_targets=len(original),attempted=len(results),not_yet_attempted=len(todo),statuses=a['pass3_statuses'],new_leads=len(discovered),remaining=len(a['pending']),global_closure='OPEN',new_unique_pdf_hashes=len({r['sha256'] for r in results if r['status']=='PDF_FETCHED'}-{r['sha256'] for r in old if r['status']=='PDF_FETCHED'}))
        (OUT/'pass3_summary.json').write_text(json.dumps(summary,indent=2),encoding='utf-8')
        (OUT/'pass3_results.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps(summary),flush=True)
    with cf.ThreadPoolExecutor(max_workers=5) as ex:
        while todo:
            # Mix hosts within a batch so neither host occupies every worker.
            batch=[]
            for _ in range(min(len(todo),20)):batch.append(todo.popleft())
            for r in ex.map(fetch,batch):
                results.append(r)
                for link in r['links']:
                    k=url_key(link['url'])
                    if k in seen or k in new_seen:continue
                    new_seen.add(k);discovered.append((link['url'],r['id'],r['depth']+1))
            checkpoint()
    # A new link is not a verified part or a verified relation.
    checkpoint()
    assert len(results)==len(original)
if __name__=='__main__':main()
