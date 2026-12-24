"""Audit the retained v4 frontier without granting compatibility from URLs.
Run with the original research index (or evidence ZIP) and v4 workbook.
Only the two proven cache-buster PDF paths are canonicalized. PHP document
selectors, product IDs, ordering suffixes, and language variants stay distinct.
"""
from __future__ import annotations
import argparse, csv, hashlib, json, re
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import parse_qs, urldefrag, urlsplit, urlunsplit, unquote
from zipfile import ZipFile
from openpyxl import load_workbook

VERSION = '2026-12-24.url-audit-1'
STATIC_JST = {'/product/pdf/jpn/JFA-J300.pdf', '/product/pdf/eng/eJFA-J300.pdf'}


def url_key(url):
    """Ignore fragments and the known JST catalogue cache token only."""
    u = urlsplit(urldefrag(url)[0])
    if (u.hostname == 'www.jst-mfg.com' and u.path in STATIC_JST
            and re.fullmatch(r'[0-9a-fA-F]{10,32}', u.query or '')):
        return urlunsplit((u.scheme, u.netloc, u.path, '', ''))
    return urldefrag(url)[0]


def frontier_digest(pending):
    return hashlib.sha256(json.dumps(pending, ensure_ascii=False, separators=(',', ':')).encode()).hexdigest()


def read_rows(book, sheet):
    ws = book[sheet]
    ws.reset_dimensions()
    it = ws.iter_rows(min_row=4, values_only=True)
    names = [str(v or '').split('\n')[-1].strip() for v in next(it)]
    return [dict(zip(names, row)) for row in it if any(v is not None for v in row)]


def jst_gate(url):
    u = urlsplit(url)
    q = parse_qs(u.query)
    if u.hostname == 'www.jst-mfg.com' and u.path == '/product/index.php' and q.get('type') == ['10']:
        return q.get('doc', [''])[0], q.get('filename', [''])[0]
    return None


def audit(index, workbook, out):
    out = Path(out); out.mkdir(parents=True, exist_ok=True)
    records = index['records']; pending = index['pending']
    if len({r[0] for r in pending}) != len(pending):
        raise ValueError('Repeated exact URL in input; preserve individual provenance before auditing.')
    by_id = {r['id']: r for r in records}
    successes = defaultdict(list); gates = defaultdict(list)
    for r in records:
        if r['status'] in {'PDF_FETCHED','HTML_FETCHED'}:
            successes[url_key(r['url'])].append(r)
        if jst_gate(r['url']): gates[jst_gate(r['url'])].append(r)
    b = load_workbook(workbook, read_only=True, data_only=True)
    try:
        parts = {r['part_id']: r for r in read_rows(b,'28_Research_Queue')}
        relations = read_rows(b,'09_호환관계')
        candidates = read_rows(b,'29_Relation_Candidates')
    finally: b.close()
    pns = defaultdict(set)
    for pid,p in parts.items(): pns[p['manufacturer'], str(p['part_number']).upper()].add(pid)
    observed = {pid for pid,p in parts.items() if p['origin']=='OBSERVED'}
    direct = set(); declared = set(); targets = defaultdict(set)
    for r in relations:
        a,z = r.get('part_id_a'),r.get('part_id_b')
        if r.get('automatic_ok') == 1:
            if a in observed and z: direct.add(z)
            if z in observed and a: direct.add(a)
    for r in candidates:
        if r.get('target_url'): targets[r['target_url']].add(r['part_id_b'])
        if r.get('relation') == 'DECLARED_MATE_PENDING_SPECS': declared.add(r['part_id_b'])
    rows=[]; retained=[]
    for url,parent,depth in pending:
        u = urlsplit(url); mk='JST' if u.hostname=='www.jst-mfg.com' else 'AMPHENOL' if u.hostname=='www.amphenol-sine.com' else u.hostname
        gate = jst_gate(url); key=url_key(url)
        old = successes[key]
        pn=''; ids=set(); alternate=[]; prior_hash=''; prior_url=''; prior_count=0
        if gate:
            doc,filename=gate
            kind={'3':'3D_DRAWING_LINK','4':'2D_DRAWING_LINK','11':'TOOL_MANUAL_LINK'}.get(doc,'DOCUMENT_LINK')
            pn=filename[:-4].upper() if filename.lower().endswith('.pdf') and '|' not in filename else ''
            alternate=[x for x in gates[gate] if x['url']!=url]
            ids=pns[mk,pn]
        elif u.path.lower().endswith('.pdf'):
            kind='CATALOG_PDF' if u.path in STATIC_JST else 'PART_DATASHEET'
            if kind=='PART_DATASHEET': pn=unquote(u.path.rsplit('/',1)[-1][:-4]).upper();ids=pns[mk,pn]
        else:
            kind='PRODUCT_PAGE'
            ids=set(targets[url]) & parts.keys()
            if len(ids)!=1:
                # A URL slug is an identity hint only. Longest exact registered prefix.
                slug=unquote(u.path.lstrip('/')).upper()
                prefixes=[code for maker,code in pns if maker==mk and slug.startswith(code+'-')]
                if prefixes:
                    pn=max(prefixes,key=len);ids=pns[mk,pn]
        pid=next(iter(ids)) if len(ids)==1 else ''
        p=parts.get(pid,{})
        if p: pn=str(p['part_number'])
        direct_relation=('OBSERVED' if pid in observed else 'SCOPED_RELATION_TO_OBSERVED' if pid in direct else 'DECLARED_MATE_PENDING_SPECS' if pid in declared else 'ACTIVE_PART' if p.get('active_database') else 'STAGED_CANDIDATE' if p else 'NO_EXACT_DB_IDENTITY')
        # A stable matching path with only a bare cache token and consistent prior bytes
        # is a duplicate retrieval target, not a claim about today's remote revision.
        hashes={x.get('sha256') for x in old if x['status']=='PDF_FETCHED'}
        duplicate=(kind=='CATALOG_PDF' and key!=url and old and len(hashes)==1 and None not in hashes and all(x['status']=='PDF_FETCHED' for x in old))
        if duplicate:
            priority=0;status='DUPLICATE_CATALOGUE';reason='Known static catalogue path, repeated identical PDF bytes in retained collection. Reuse archived revision; refresh once per revision if needed.'
            prior_hash=next(iter(hashes));prior_url=old[0]['url'];prior_count=len(old)
        elif pid in declared:
            priority=1;status='DECLARED_MATE_PRIORITY';reason='Manufacturer-declared mate already recorded, but target specification incomplete.'
        elif kind=='TOOL_MANUAL_LINK':
            priority=1;status='TOOL_MANUAL_PRIORITY';reason='JFA J300 installation/tool documentation; actual file and process applicability still need verification.'
        elif kind!='3D_DRAWING_LINK' and (pid in observed or pid in direct):
            priority=1;status='DIRECT_PART_PRIORITY';reason='Observed part or source-backed scoped relation to an observed part; check missing dimensions/specifications.'
        elif kind=='3D_DRAWING_LINK':
            priority=4;status='SUPPLEMENTAL_3D';reason='3D drawing can support mechanical envelope; not primary evidence of electrical/contact compatibility. Retain, do not delete.'
        elif p.get('active_database'):
            priority=2;status='ACTIVE_PART_EVIDENCE';reason='Existing active part, additional exact document/page may fill missing fields. Not proven redundant.'
        else:
            priority=3;status='CANDIDATE_REVIEW';reason='Related item or catalogue drawing, not a verified relation; verify exact part and relevance before promoting.'
        if alternate:
            reason+=' Prior same filename/document selector in another series/language returned '+','.join(sorted({x['status'] for x in alternate}))+', not necessarily the actual drawing.'
        row=dict(url=url,canonical_url=key,manufacturer=mk,kind=kind,priority=priority,status=status,part_id=pid,part_number=pn,part_relevance=direct_relation,research_state=p.get('state',''),parent_id=parent,parent_url=by_id.get(parent,{}).get('url',''),depth=depth,prior_url=prior_url,prior_pdf_sha256=prior_hash,prior_identical_pdf_fetches=prior_count,alternate_gate_url=alternate[0]['url'] if alternate else '',reason=reason,automatic_ok=0)
        rows.append(row)
        if not duplicate:retained.append((priority,depth,url,parent))
    retained.sort()
    queued=[[url,parent,depth] for _,depth,url,parent in retained]
    assert len(rows)==len(pending)==len(queued)+sum(r['status']=='DUPLICATE_CATALOGUE' for r in rows)
    assert all(r['automatic_ok']==0 for r in rows)
    summary=dict(version=VERSION,original_pending=len(pending),original_frontier_sha256=frontier_digest(pending),duplicate_catalogue=sum(r['status']=='DUPLICATE_CATALOGUE' for r in rows),remaining_unique_retrieval_targets=len(queued),status_counts=dict(Counter(r['status'] for r in rows)),kind_counts=dict(Counter(r['kind'] for r in rows)),priority_counts=dict(Counter(str(r['priority']) for r in rows)),alternate_gate_links=sum(bool(r['alternate_gate_url']) for r in rows),declared_mate_parts=sorted({r['part_number'] for r in rows if r['status']=='DECLARED_MATE_PRIORITY'}),prior_fetch_count=len(records),prior_unique_pdf_hashes=len({r['sha256'] for r in records if r['status']=='PDF_FETCHED' and r.get('sha256')}),new_documents_verified=0,global_closure='OPEN',note='Audit of historical frontier, not new document downloads or new compatibility approvals. Unique targets are not unique document contents. Existing workbook counts remain the v4 collection snapshot.')
    with (out/'catalog_url_audit.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(sorted(rows,key=lambda x:(x['priority'],x['manufacturer'],x['part_number'],x['url'])))
    (out/'catalog_url_queue.json').write_text(json.dumps(dict(version=VERSION,original_frontier_sha256=summary['original_frontier_sha256'],pending=queued,priority_by_url={r['url']:r['priority'] for r in rows if r['priority']},removed_duplicate_urls=[r['url'] for r in rows if not r['priority']],global_closure='OPEN'),ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    (out/'catalog_url_summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    return summary


def main():
    p=argparse.ArgumentParser();p.add_argument('--index',required=True);p.add_argument('--workbook',default='data/harness_parts_db.xlsx');p.add_argument('--output',default='data');a=p.parse_args()
    if a.index.endswith('.zip'):
        with ZipFile(a.index) as z: index=json.loads(z.read('index.json'))
    else: index=json.loads(Path(a.index).read_text(encoding='utf-8'))
    print(json.dumps(audit(index,a.workbook,a.output),ensure_ascii=False,indent=2))

if __name__=='__main__':main()
