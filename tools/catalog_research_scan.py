"""Public manufacturer-source collection for the closed-loop catalogue audit.
Fetch results are research candidates, NEVER compatibility approvals.
Bounded execution checkpoints all unfinished URLs and records HTTP failures.
"""
from __future__ import annotations
import argparse, concurrent.futures, hashlib, json, re, threading, time
from collections import deque
from pathlib import Path
from urllib.parse import urlparse, urljoin, urldefrag
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from catalog_url_audit import url_key

ALLOWED = ('te.com','harting.com','amphenol-sine.com','amphenol-industrial.com','amphenol.com','jst-mfg.com','molex.com','connector.fujikura.com','phoenixcontact.com','dwyeromega.com','omega.com','lapp.com','lappkabel.com','multimedia.3m.com','multicomp-pro.com','pasternack.com','murrelektronik.com','yonho.com','yeonho.com','dinkle.com','farnell.com','hcytech.com.tw','gec-tokyo.co.jp','xppower.com')
SEEDS = [
'https://www.amphenol-sine.com/RT06122SNH-Plug-Female-4-Contacts-Contact-Sizes-25mm-20-23A-5A500V-Shell-Size-12_p_6366.html',
'https://www.amphenol-sine.com/RT0B-12CG-NS1-Backshell-90%C2%B0-Shell-Size-12-65-100mm_p_1327.html',
'https://www.te.com/en/product-T2070164201-000.html',
'https://www.te.com/en/product-T1330160140-000.html',
'https://www.farnell.com/datasheets/4601593.pdf',
'https://order.jst-mfg.com/InternetShop/app/pdf_show.php?kbn=1&key=eJFA-J300.pdf',
'https://www.amphenol-sine.com/pdf/catalog/CAT-ECOMATE-AQ.pdf',
]
locks = {}; guard=threading.Lock(); last={}

def allowed(url):
    p=urlparse(url);host=(p.hostname or '').lower()
    return p.scheme=='https' and not p.username and any(host==d or host.endswith('.'+d) for d in ALLOWED)

def table(ws):
    ws.reset_dimensions();it=ws.iter_rows(min_row=4,values_only=True)
    hs=[str(v or '').split('\n')[-1].strip() for v in next(it)]
    return [dict(zip(hs,r)) for r in it if any(v is not None for v in r)]

def download(url,out):
    host=urlparse(url).hostname
    with guard: lock=locks.setdefault(host,threading.Lock())
    rid=hashlib.sha256(url.encode()).hexdigest()[:16]
    record={'url':url,'id':rid,'fetched_utc':time.strftime('%Y-%m-%dT%H:%M:%SZ',time.gmtime()),'status':'ERROR','links':[]}
    try:
        with lock:
            time.sleep(max(0,.4-(time.monotonic()-last.get(host,0))))
            last[host]=time.monotonic()
            response=requests.get(url,timeout=(8,22),headers={'User-Agent':'SEMES-CatalogResearch/1.0 (public manufacturer documentation verification)'},allow_redirects=False,stream=True)
            for _ in range(5):
                if response.status_code not in (301,302,303,307,308):break
                target=urljoin(response.url,response.headers.get('Location',''))
                response.close()
                if not allowed(target):raise ValueError('redirect outside approved document hosts')
                response=requests.get(target,timeout=(8,22),headers={'User-Agent':'SEMES-CatalogResearch/1.0'},allow_redirects=False,stream=True)
            record.update(http_status=response.status_code,final_url=response.url)
            if response.status_code!=200:
                record['status']='HTTP_ERROR';response.close();return record
            chunks=[];size=0
            for chunk in response.iter_content(65536):
                size+=len(chunk)
                if size>35_000_000:raise ValueError('document exceeds 35MB collection limit')
                chunks.append(chunk)
            content=b''.join(chunks);response.close()
        record['sha256']=hashlib.sha256(content).hexdigest();record['bytes']=len(content)
        if content.startswith(b'%PDF'):
            path=out/(rid+'.pdf');path.write_bytes(content)
            import pymupdf
            with pymupdf.open(path) as doc:
                pages=[p.get_text() for p in doc]
            (out/(rid+'.txt')).write_text('\n'.join('\n--- PDF PAGE '+str(i+1)+' ---\n'+v for i,v in enumerate(pages)),encoding='utf-8')
            record.update(status='PDF_FETCHED',pages=len(pages),path=path.name)
        else:
            soup=BeautifulSoup(content,'html.parser')
            for tag in soup(['script','style','nav','footer']):tag.decompose()
            text=soup.get_text('\n',strip=True)
            (out/(rid+'.txt')).write_text(text,encoding='utf-8')
            (out/(rid+'.html')).write_bytes(content)
            record.update(status='HTML_FETCHED',title=soup.title.get_text(' ',strip=True) if soup.title else '',path=rid+'.txt')
            links=[]
            for a in soup.find_all('a',href=True):
                href=urldefrag(urljoin(response.url,a['href']))[0]
                if not allowed(href):continue
                label=a.get_text(' ',strip=True)
                is_product=('amphenol-sine.com' in href and re.search(r'_p_\d+\.html$',href))
                is_pdf=('.pdf' in href.lower() or 'DocFormat=pdf' in href)
                if is_product or is_pdf:
                    links.append({'url':href,'label':label,'kind':'DISCOVERED_CANDIDATE' if is_product else 'DOCUMENT'})
            record['links']=list({l['url']:l for l in links}.values())
            # A challenge page is not evidence even when the HTTP status is 200.
            if re.search(r'access denied|just a moment|verify you are human|enable javascript and cookies',text[:1000],re.I):
                record['status']='ACCESS_BLOCKED'
    except Exception as exc:record['error']=str(exc)
    return record

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--max-pages',type=int,default=700);ap.add_argument('--output',default='research_scan');args=ap.parse_args()
    out=Path(args.output);out.mkdir(parents=True,exist_ok=True)
    book=load_workbook('data/harness_parts_db.xlsx',read_only=True,data_only=True)
    parts=table(book['02_품목마스터']);aliases=table(book['25_공식품번별칭']);book.close()
    queue=deque();seen=set();records=[];seed_map={}
    def enqueue(url,parent,depth):
        url=urldefrag(url)[0]; key=url_key(url)
        if not allowed(url) or key in seen:return
        seen.add(key);queue.append((url,parent,depth))
    for url in SEEDS:enqueue(url,'USER_REPORTED',0)
    for p in parts:
        pid=p['part_id'];maker=p['manufacturer'];pn=str(p['part_number'])
        urls=[p.get('catalog_url'),p.get('application_catalog_url')]
        if maker=='HARTING' and re.fullmatch(r'\d{11}',pn):urls.insert(0,'https://www.harting.com/en-US/p/'+pn)
        if maker=='TE Connectivity':
            names=[pn]+[str(a['alias']) for a in aliases if a['part_id']==pid]
            code=next((x for x in names if re.fullmatch(r'(?:\d+-)?\d+-\d+|T\d+-\d+',x)),None)
            if code:urls.insert(0,'https://www.te.com/en/product-'+code+'.html')
        for url in urls:
            if isinstance(url,str) and allowed(url):
                seed_map.setdefault(urldefrag(url)[0],[]).append(pid);enqueue(url,pid,0)
    with concurrent.futures.ThreadPoolExecutor(max_workers=5) as ex:
        while queue and len(records)<args.max_pages:
            batch=[queue.popleft() for _ in range(min(10,len(queue),args.max_pages-len(records)))]
            results=list(ex.map(lambda item:download(item[0],out),batch))
            for item,r in zip(batch,results):
                url,parent,depth=item;r.update(parent=parent,depth=depth,seed_part_ids=seed_map.get(url,[]));records.append(r)
                # Related products are queued for investigation; NOT granted compatibility.
                if r['status']=='HTML_FETCHED':
                    for link in r['links']:
                        if depth<8:enqueue(link['url'],r['id'],depth+1)
            (out/'index.json').write_text(json.dumps({'records':records,'pending':list(queue),'seed_parts':len(parts),'limit':args.max_pages,'approval':'NONE_RESEARCH_ONLY'},ensure_ascii=False,indent=2),encoding='utf-8')
            print('collected',len(records),'pending',len(queue),flush=True)
    from collections import Counter
    print(json.dumps(dict(Counter(r['status'] for r in records)),indent=2))
if __name__=='__main__':main()
