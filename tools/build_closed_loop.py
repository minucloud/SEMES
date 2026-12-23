"""Build a provenance-preserving catalogue graph and its unfinished research frontier.
Fetch success, product recommendations, and part identity NEVER imply compatibility.
Rebuild from the immutable v3 seed so repeated executions cannot duplicate evidence.
"""
from __future__ import annotations
import argparse
from collections import Counter, defaultdict, deque
from copy import copy
import hashlib
import json
from pathlib import Path
import re
import sys
import unicodedata
from urllib.parse import urljoin, urlparse, urldefrag
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from catalog_v4_data import reviewed_catalogue, VERSION
from catalog_rules_v3 import normalized_fact
from tools.enrich_catalog import MASTER, FACTS, REL, SOURCES, META, headers, rows, norm, extend_headers, new_sheet, cache_formulas

PARSER_VERSION = 'closed-loop-product-parser-3'
REQUIRED = {
    'CONTACT': ['contact_gender','wire_awg_set','insulation_min_mm','insulation_max_mm','plating','crimp_tool'],
    'CONNECTOR': ['positions','contact_gender','termination'],
    'INSERT': ['positions','contact_gender','termination'],
    'FRAME': ['shell_size','module_capacity'],
    'BACKSHELL': ['shell_size','clamp_min_mm','clamp_max_mm'],
    'GLAND': ['thread','clamp_min_mm','clamp_max_mm'],
    'HOOD': ['shell_size','entry'], 'HOUSING': ['shell_size','mounting_type'],
    'TOOL': ['tool_type'], 'CABLE': ['conductor_mm2','cable_od_mm','catalog_voltage_V'],
}

def append_row(ws, record):
    state = getattr(ws, '_append_v4', None)
    if state is None:
        hs = headers(ws)
        last = ws.max_row
        index = 5 if last == 5 and not any(c.value is not None for c in ws[5]) else last + 1
        state = [hs,index,[copy(ws.cell(5,j)._style) for j in range(1,len(hs)+1)]]
        ws._append_v4 = state
    hs,index,styles = state
    for j,h in enumerate(hs,1):
        c = ws.cell(index,j,record.get(h)); c._style = copy(styles[j-1])
        c.alignment = Alignment(vertical='top',wrap_text=True)
        if isinstance(c.value,str):
            c.value = c.value[:32767]; c.data_type = 's'; c.number_format = '@'
            if c.value.startswith('https://') and ' | ' not in c.value and not ws.title.startswith(('29_','30_','31_')):
                c.hyperlink = c.value; c.font = Font(name='Calibri',size=11,color='008040',underline='single')
    ws.row_dimensions[index].height = 60
    ws.auto_filter.ref = f'A4:{get_column_letter(len(hs))}{index}'
    state[1] += 1
    return index

def clean(value):
    return unicodedata.normalize('NFKC',str(value or '')).replace('\u200c','').strip()

def parse_product(folder, rec):
    host = urlparse(rec['url']).hostname or ''
    path = Path(folder)/(rec['id']+'.html')
    if rec['status'] != 'HTML_FETCHED' or not path.is_file() or not host.endswith(('amphenol-sine.com','harting.com')):
        return None
    soup = BeautifulSoup(path.read_bytes(),'lxml')
    text = soup.get_text('\n',strip=True); labels = {}; facts = {}; links = []
    if host.endswith('amphenol-sine.com'):
        match = re.search(r'PART NUMBER:\s*([A-Za-z0-9][A-Za-z0-9._/-]+)',text)
        if not match: return None
        maker,pn = 'AMPHENOL',match.group(1).upper()
        for li in soup.select('li'):
            title,value = li.select_one('.feat-title'),li.select_one('.feat-name')
            if title and value:
                labels[clean(title.get_text()).rstrip(':')] = clean(value.get_text(' ',strip=True))
        if not labels: return None
        prefix = [v.strip() for v in text[:match.start()].splitlines() if v.strip()]
        cat = {'Plug':'CONNECTOR','Receptacle':'CONNECTOR','Contact':'CONTACT','Backshell':'BACKSHELL','Tool':'TOOL','Dust Cap':'CAP'}.get(prefix[-1] if prefix else '', 'UNCLASSIFIED')
        if pn.startswith(('RT0B','RT0L','RT0S')): cat = 'BACKSHELL'
        if pn.startswith(('MFX','QXRT')): cat = 'TOOL'
        gender = labels.get('Contact Pin or Socket') or labels.get('Contact Type (Pin/Socket)')
        if gender and gender.upper() in ('PIN','SOCKET'):
            facts['contact_gender'] = gender.upper()
            if cat == 'UNCLASSIFIED' and pn.startswith(('MS','MP','SP','SS')): cat = 'CONTACT'
        if labels.get('Shell Size'): facts['shell_size'] = labels['Shell Size']
        for label,field in [('Material','material'),('Backshell Type','entry'),('IP Rating','ip_condition')]:
            if labels.get(label): facts[field] = labels[label]
        plating = labels.get('Plating','').upper()
        if plating in ('TIN','SILVER','GOLD'): facts['plating'] = plating
        for label,field in [('Volt','catalog_voltage_V'),('Current Rating','catalog_current_A')]:
            value = labels.get(label,'')
            if re.fullmatch(r'\d+(?:\.\d+)?\s*[AV]?',value): facts[field] = float(re.search(r'[\d.]+',value).group())
        wire = labels.get('Wire Range','')
        match = re.search(r'(\d{1,2})\s*-\s*(\d{1,2})\s*AWG',wire,re.I)
        if match: facts['wire_awg_set'] = '..'.join(map(str,sorted(map(int,match.groups()))))
        match = re.search(r'(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*mm[2²]',wire,re.I)
        if match: facts['wire_min_mm2'],facts['wire_max_mm2'] = sorted(map(float,match.groups()))
        match = re.fullmatch(r'(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*mm',labels.get('Cable Diameter Range',''),re.I)
        if match: facts['clamp_min_mm'],facts['clamp_max_mm'] = map(float,match.groups())
        match = re.search(r'(-?\d+)\s*°?C\s*to\s*\+?(\d+)\s*°?C',labels.get('Temperature Range',''))
        if match: facts['temp_min_C'],facts['temp_max_C'] = map(float,match.groups())
        # Only product-card related blocks, never the site's global navigation catalogue.
        for a in soup.select('.relatedBlock a[href]'):
            url = urljoin(rec['url'],a['href']); label = a.get_text(' ',strip=True)
            if '_p_' in url and label: links.append(dict(url=url,label=label,kind='RELATED_ITEM_NOT_COMPATIBILITY'))
    else:
        match = re.search(r'Article No\.:\s*((?:\d[ ]*){11})',text)
        if not match: return None
        maker,pn = 'HARTING',re.sub(r'\s','',match.group(1))
        for tr in soup.find_all('tr'):
            th,td = tr.find('th'),tr.find('td')
            if th is not None and td is not None:
                key,value = clean(th.get_text(' ',strip=True)),clean(td.get_text(' ',strip=True))
                if key and value: labels[key] = value
        if not labels: return None
        accessory,category = labels.get('Type of accessory','').lower(),labels.get('Category','').lower()
        cat = 'FRAME' if 'frame' in accessory else 'GLAND' if 'gland' in accessory else 'INSERT' if category in ('modules','inserts') else 'CONTACT' if category == 'contacts' else 'UNCLASSIFIED'
        gender = labels.get('Gender','').upper()
        if gender in ('MALE','FEMALE'): facts['contact_gender'] = 'PIN' if gender == 'MALE' else 'SOCKET'
        number = labels.get('Number of contacts','')
        if number.isdigit(): facts['positions'] = int(number)
        size = labels.get('Size','')
        if re.fullmatch(r'\d+\s*[A-Z]',size): facts['shell_size'] = size
        elif re.fullmatch(r'(?:Pg|M)\s*\d+(?:\.\d+)?',size,re.I): facts['thread_nominal'] = size
        for label,field in [('Termination method','termination'),('Size of the module','module_width_note'),('Material','material'),('Surface (contacts)','plating_note'),('Tightening torque','torque_conditions'),('Stripping length','strip_length_conditions'),('Rated current acc. to UL','current_ul_conditions'),('Rated voltage acc. to UL','voltage_ul_conditions')]:
            if labels.get(label): facts[field] = labels[label]
        finish = labels.get('Surface (contacts)','').lower()
        if finish in ('silver plated','gold plated','tin plated'): facts['plating'] = finish.split()[0].upper()
        for label,lo,hi in [('Clamping range','clamp_min_mm','clamp_max_mm'),('Conductor cross-section (mm2)','wire_min_mm2','wire_max_mm2')]:
            match = re.fullmatch(r'(\d+(?:\.\d+)?)\s*\.{3}\s*(\d+(?:\.\d+)?)\s*mm(?:2)?',labels.get(label,''))
            if match: facts[lo],facts[hi] = map(float,match.groups())
        match = re.fullmatch(r'(-?\d+)\s*\.{3}\s*\+?(\d+)\s*°C',labels.get('Limiting temperature',''))
        if match: facts['temp_min_C'],facts['temp_max_C'] = map(float,match.groups())
        for label,field,unit in [('Rated current','catalog_current_A','A'),('Rated voltage','catalog_voltage_V','V')]:
            match = re.fullmatch(r'\s*([\d,.]+)\s*'+unit,labels.get(label,''))
            if match: facts[field] = float(match.group(1).replace(',',''))
        match = re.search(r'for\s+(\d+)\s+modules',labels.get('Description of the accessory',''))
        if match: facts['module_capacity'] = int(match.group(1))
        for a in soup.find_all('a',href=True):
            url,label = urljoin(rec['url'],a['href']),a.get_text(' ',strip=True)
            match = re.search(r'/p/(?:[^/?]+/)?(\d{11})(?:[?#]|$)',url)
            if match and match.group(1) != pn:
                links.append(dict(url=url,label=match.group(1),kind='SUCCESSOR_NOT_MATING' if 'successor' in label.lower() else 'RELATED_ITEM_NOT_COMPATIBILITY'))
    return dict(manufacturer=maker,part_number=pn,category=cat,labels=labels,facts=facts,links=list({a['url']:a for a in links}.values()))

def build(seed,output,research):
    seed,output,research = Path(seed),Path(output),Path(research)
    book = load_workbook(seed)
    if '28_Research_Queue' in book.sheetnames: raise ValueError('Rebuild from immutable v3 seed, not an already expanded workbook')
    master,factws,relws = book[MASTER],book[FACTS],book[REL]
    original = rows(master); seed_ids = {r['part_id'] for _,r in original}; active_ids = set(seed_ids)
    parts = {r['part_id']:dict(r) for _,r in original}; index = defaultdict(set); canonical = {}
    for pid,p in parts.items(): index[norm(p['manufacturer'],p['part_number'])].add(pid)
    canonical = {key:set(ids) for key,ids in index.items()}
    aliasws = book['25_공식품번별칭']
    for _,r in rows(aliasws): index[norm(r['manufacturer'],r['alias'])].add(r['part_id'])
    source_ids = {r['source_id'] for _,r in rows(book[SOURCES])}; urls = {}; issues = []; raw = []; discoveries = []; fetchrows = []
    def source(sid,maker,title,url,page):
        urls[sid] = url
        if sid not in source_ids:
            source_ids.add(sid)
            append_row(book[SOURCES],dict(source_id=sid,manufacturer=maker,title=title,url=url,scope='MANUFACTURER_EVIDENCE',location=page,checked_on='2026-12-24',verification_note='Identity, specification evidence and interface approval are separate.'))
    manifest = reviewed_catalogue()
    for sid,(maker,title,url,page) in manifest['sources'].items(): source('V4_'+sid,maker,title,url,page)
    def ensure(maker,pn,category='UNCLASSIFIED',family=None,sid='',aliases=(),reviewed=False,publish=False):
        key = norm(maker,pn); ids = canonical.get(key,set()) or index.get(key,set())
        if len(ids) > 1:
            issues.append(dict(part_id='',kind='AMBIGUOUS_IDENTITY',detail=maker+' '+pn,source_url=urls.get(sid,''))); return None
        pid = next(iter(ids),None)
        if pid is None:
            pid = 'V4-'+hashlib.sha256('|'.join(key).encode()).hexdigest()[:10].upper()
            parts[pid] = dict(part_id=pid,manufacturer=maker,part_number=pn,category=category,family=family,origin='CATALOG_CANDIDATE',evidence_status='PARTIAL_CATALOG_VERIFIED' if reviewed else 'DISCOVERED_UNVERIFIED',pdf_count_lower=0,pdf_count_upper=0,usage_note='Catalogue discovery, not observed company usage.',catalog_url=urls.get(sid) if reviewed else None,catalog_link_scope='CATALOGUE_TABLE' if reviewed else 'REFERENCE_ONLY',engineering_approval='NOT_REVIEWED',remarks='Unreviewed specifications and outgoing relationships remain in the research queue.')
            index[key].add(pid); canonical[key] = {pid}
        p = parts[pid]
        if (reviewed or publish) and pid not in active_ids: append_row(master,p); active_ids.add(pid)
        if reviewed:
            p.update(category=category,family=family,evidence_status='PARTIAL_CATALOG_VERIFIED',application_catalog_url=urls.get(sid))
        elif p['category'] == 'UNCLASSIFIED' and category != 'UNCLASSIFIED': p['category'] = category
        for alias in aliases:
            ak = norm(maker,alias)
            if index.get(ak,set())-{pid}:
                issues.append(dict(part_id=pid,kind='ALIAS_COLLISION',detail=alias,source_url=urls.get(sid,''))); continue
            if ak != key and pid not in index[ak]:
                append_row(aliasws,dict(part_id=pid,manufacturer=maker,alias=alias,canonical_part_number=p['part_number'],identity_status='CATALOG_ALIAS_CONFIRMED',source_id=sid,source_url=urls[sid],source_location=manifest['sources'][sid[3:]][3]))
                index[ak].add(pid)
        return pid
    factkeys = {(r['part_id'],r['field'],str(r['value']),str(r.get('source_id'))) for _,r in rows(factws)}
    def fact(pid,field,value,sid,page):
        if pid is None or value is None: return
        key = (pid,field,str(value),sid)
        if key in factkeys: return
        factkeys.add(key); p = parts[pid]
        unit = next((u for suffix,u in [('_mm2','mm2'),('_mm','mm'),('_A','A'),('_V','V'),('_C','C'),('_um','um')] if field.endswith(suffix)),'')
        append_row(factws,dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],field=field,value=value,value_number=value if isinstance(value,(int,float)) else None,value_text=str(value),unit=unit,evidence_scope='CATALOG_TABLE' if sid.startswith('V4_') else 'EXACT_PRODUCT',condition=page,source_id=sid,source_url=urls[sid],engineering_approval='NOT_REVIEWED'))
    for p in manifest['parts']: ensure(p['manufacturer'],p['part_number'],p['category'],p['family'],'V4_'+p['source_id'],p['aliases'],True)
    def resolve(maker,pn):
        ids = index.get(norm(maker,pn),set())
        if len(ids) != 1: raise ValueError('Missing/ambiguous endpoint: '+maker+' '+pn)
        return next(iter(ids))
    for f in manifest['facts']: fact(resolve(f['manufacturer'],f['part_number']),f['field'],f['value'],'V4_'+f['source_id'],f['source_location'])
    relationkeys = set()
    def relation(a,b,scope,decision,sid,page,note,required=None,declared=False):
        if a not in active_ids or b not in active_ids: raise ValueError('Reviewed relation endpoint is not in active DB')
        signature = (min(a,b),max(a,b),scope,decision,json.dumps(required or {},sort_keys=True))
        if signature in relationkeys: return
        relationkeys.add(signature)
        kind = {'CONTACT_FIT':'USES_CONTACT','CONTACT_ELIGIBILITY':'USES_CONTACT','MATING_INTERFACE':'MATES_WITH','MATING_DECLARED':'MATES_WITH','FRAME_HOOD':'MOUNTS_FRAME','MODULE_FRAME':'MOUNTS_MODULE','BACKSHELL_FIT':'USES_BACKSHELL','TOOL_SELECTION':'USES_TOOL'}[scope]
        append_row(relws,dict(relation_id='V4_'+hashlib.sha256(str(signature).encode()).hexdigest()[:14].upper(),manufacturer_a=parts[a]['manufacturer'],entity_a=parts[a]['part_number'],relation_type=kind,manufacturer_b=parts[b]['manufacturer'],entity_b=parts[b]['part_number'],scope='EXACT_PN_INTERFACE',evidence_status='MANUFACTURER_DECLARED' if declared else 'CATALOG_VERIFIED',catalog_decision=decision,conditions=note,source_id=sid,engineering_approval='NOT_REVIEWED',automatic_ok=int(decision=='OK'),part_id_a=a,part_id_b=b,source_url=urls[sid],rule_schema='MECHANICAL_V4',decision_scope=scope,mechanical_decision=decision,source_location=page,required_context_json=json.dumps(required or {}),basis_type='EXPLICIT_MANUFACTURER_MATING_FIELD' if declared else 'MANUFACTURER_TABLE'))
    for r in manifest['relations']: relation(resolve(r['manufacturer'],r['a']),resolve(r['manufacturer'],r['b']),r['scope'],r['decision'],'V4_'+r['source_id'],r['source_location'],r['conditions'],r['required'])
    scan = json.loads((research/'index.json').read_text(encoding='utf-8')); records = scan['records']; products = {}; recmap = {r['id']:r for r in records}; urlmap = {urldefrag(r['url'])[0]:r['id'] for r in records}
    cachefile = research/'parsed-v4.json'; cache = json.loads(cachefile.read_text()) if cachefile.is_file() else {}
    if cache.get('parser_version') != PARSER_VERSION: cache = {'parser_version':PARSER_VERSION,'records':{}}
    print('Reviewed tables registered; parsing source pages',flush=True)
    for n,r in enumerate(records):
        fetchrows.append(dict(source_id='FETCH_'+r['id'],url=r['url'],status=r['status'],http_status=r.get('http_status'),sha256=r.get('sha256'),depth=r.get('depth'),parent=r.get('parent'),seed_part_ids=', '.join(r.get('seed_part_ids',[])),review_status='FETCHED_NOT_EXHAUSTIVELY_REVIEWED',error=r.get('error')))
        cached = cache['records'].get(r['id'])
        if cached and cached['sha'] == r.get('sha256'): p = cached['product']
        else:
            p = parse_product(research,r); cache['records'][r['id']] = dict(sha=r.get('sha256'),product=p)
        if n % 100 == 0: print('Source',n,'/',len(records),flush=True); cachefile.write_text(json.dumps(cache,ensure_ascii=False),encoding='utf-8')
        if not p: continue
        sid = 'FETCH_'+r['id']; source(sid,p['manufacturer'],r.get('title','Product'),r['url'],'Exact product identity and labelled specification fields')
        pid = ensure(p['manufacturer'],p['part_number'],p['category'],sid=sid,publish=bool(p['facts']))
        if not pid: continue
        p = dict(p,part_id=pid); products[r['id']] = p
        parts[pid]['catalog_url'] = r['url']; parts[pid]['catalog_link_scope'] = 'EXACT_PRODUCT_PAGE'
        for label,value in p['labels'].items(): raw.append(dict(part_id=pid,label=label,value=value,source_id=sid,source_url=r['url'],review_scope='LABELLED_PRODUCT_FIELD'))
        for field,value in p['facts'].items(): fact(pid,field,value,sid,'Exact product SPECIFICATIONS; original labelled fields retained in 31_Catalogue_Fields')
    cachefile.write_text(json.dumps(cache,ensure_ascii=False),encoding='utf-8')
    for rid,p in products.items():
        for link in p['links']:
            target = products.get(urlmap.get(urldefrag(link['url'])[0],'')); pid = target.get('part_id') if target else None
            if not pid:
                token = (link.get('label') or '').strip().split(' ')[0]
                if re.fullmatch(r'(?:[A-Z][A-Z0-9._/-]{3,65}|\d{9,11})',token,re.I) and re.search(r'\d',token): pid = ensure(p['manufacturer'],token.upper())
            if pid and pid != p['part_id']: discoveries.append(dict(part_id_a=p['part_id'],part_id_b=pid,relation=link['kind'],source_url=recmap[rid]['url'],target_url=link['url'],review_status='NOT_COMPATIBILITY_APPROVAL',automatic_ok=0))
    # Only the literal base PN of an explicitly named mate; asterisk suffix families remain unresolved.
    for rid,p in products.items():
        if p['manufacturer'] != 'AMPHENOL' or p['part_id'] not in active_ids: continue
        named = p['labels'].get('Mating Parts','')
        for pn in sorted(set(re.findall(r'\bRT(?:0W|0)[A-Z0-9-]+',named))):
            ids = index.get(norm('AMPHENOL',pn),set())
            other = next(iter(ids)) if len(ids) == 1 else ensure('AMPHENOL',pn)
            if not other or other == p['part_id']: continue
            if other not in active_ids:
                discoveries.append(dict(part_id_a=p['part_id'],part_id_b=other,relation='DECLARED_MATE_PENDING_SPECS',source_url=recmap[rid]['url'],target_url='',review_status='TARGET_SPEC_REVIEW_REQUIRED',automatic_ok=0)); continue
            relation(p['part_id'],other,'MATING_DECLARED','OK','FETCH_'+rid,'Exact product / Mating Parts','Literal manufacturer mating designation: '+named+'. Only this exact base PN is evaluated; suffix variations, electrical and process requirements are separate.',declared=True)
    discoveries = list({(r['part_id_a'],r['part_id_b'],r['source_url']):r for r in discoveries}.values())
    graph = defaultdict(set); positive = Counter(); candidates = Counter()
    for _,r in rows(relws):
        a,b = r.get('part_id_a'),r.get('part_id_b')
        if a and b:
            if a not in active_ids or b not in active_ids: raise ValueError('Dangling approved endpoint')
            graph[a].add(b); graph[b].add(a)
            if r.get('automatic_ok') == 1: positive[a] += 1; positive[b] += 1
    for r in discoveries: graph[r['part_id_a']].add(r['part_id_b']); candidates[r['part_id_a']] += 1
    depth = {p:0 for p in seed_ids}; parents = {p:'' for p in seed_ids}; queue = deque(sorted(seed_ids))
    while queue:
        a = queue.popleft()
        for b in sorted(graph[a]):
            if b not in depth: depth[b] = depth[a]+1; parents[b] = a; queue.append(b)
    grouped = defaultdict(list)
    for _,f in rows(factws):
        if f.get('evidence_scope') in ('EXACT_PRODUCT','CATALOG_TABLE') and f.get('source_url'): grouped[f['part_id'],f['field']].append(f)
    exact = defaultdict(dict); conflicts = defaultdict(list)
    for (pid,field),fs in grouped.items():
        values = {normalized_fact(f['value'],field) for f in fs}
        if len(values) == 1:
            kind,value = next(iter(values)); exact[pid][field] = ','.join(map(str,value)) if kind == 'awg' else value
        else:
            conflicts[pid].append(field); issues.append(dict(part_id=pid,kind='SPEC_CONFLICT',detail=field+': '+repr([f['value'] for f in fs]),source_url=' | '.join(sorted({f['source_url'] for f in fs}))))
    research_rows = []
    for pid,p in parts.items():
        missing = [f for f in REQUIRED.get(p['category'],['manufacturer_specification']) if f not in exact[pid]]
        state = 'CONFLICT_REVIEW' if conflicts[pid] else 'SOURCE_REQUIRED' if not exact[pid] else 'PARTIAL_SPECS' if missing else 'SPEC_FIELDS_PRESENT'
        research_rows.append(dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],active_database=int(pid in active_ids),origin=p['origin'],parent_part_id=parents.get(pid),graph_depth=depth.get(pid),state=state,field_count=len(exact[pid]),missing_fields=', '.join(missing),conflicts=', '.join(conflicts[pid]),reviewed_positive_relations=positive[pid],candidate_relations=candidates[pid],outgoing_review_complete=0,closure_complete=0,next_action='Review exact contacts, mates, accessories and source conditions. Newly discovered endpoints remain in this same queue.',source_url=p.get('application_catalog_url') or p.get('catalog_url')))
        p['mandatory_missing'] = ', '.join(missing)
    missing_finish = next((pid for pid,p in parts.items() if p['part_number'] == 'SF3F-41-P2.0'),'')
    issues.append(dict(part_id=missing_finish,kind='INCOMPLETE_ORDER_CODE',detail='JST finish code omitted. GF/GI/T are not silently interchangeable.',source_url=manifest['sources']['JST_J300'][2]))
    extend_headers(master,['research_state_v4','closure_complete_v4']); mh = {h:i+1 for i,h in enumerate(headers(master))}; byqueue = {r['part_id']:r for r in research_rows}
    for i,r in rows(master):
        p = parts[r['part_id']]
        for field in ('category','family','evidence_status','mandatory_missing','application_catalog_url','catalog_url','catalog_link_scope'):
            if field in mh: master.cell(i,mh[field]).value = p.get(field)
        master.cell(i,mh['research_state_v4'],byqueue[p['part_id']]['state']); master.cell(i,mh['closure_complete_v4'],0)
    detailtypes = [({'CONNECTOR','INSERT'},'04_커넥터'),({'CONTACT','TERMINAL_LUG','FERRULE'},'05_핀접점'),({'FRAME','HOOD','HOUSING','GLAND','GLAND_ADAPTER','BACKSHELL','TOOL','SEAL','CAP'},'06_기구글랜드'),({'CABLE','RF_CABLE','RF_CONNECTOR','HV_CONNECTOR','THERMOCOUPLE_CONNECTOR','THERMOCOUPLE_CONTACT'},'07_전선열전대')]
    for categories,sheet in detailtypes:
        ws = book[sheet]; existing = {r['part_id']:i for i,r in rows(ws)}
        extend_headers(ws,sorted({f for pid,p in parts.items() if p['category'] in categories and pid in active_ids for f in exact[pid]})+['research_state_v4'])
        dh = {h:i+1 for i,h in enumerate(headers(ws))}
        for pid,p in parts.items():
            if pid not in active_ids or p['category'] not in categories: continue
            record = dict(p); record.update(exact[pid]); record['research_state_v4'] = byqueue[pid]['state']
            if pid not in existing: append_row(ws,record)
            else:
                for field in set(exact[pid])|{'family','evidence_status','mandatory_missing','application_catalog_url','research_state_v4'}:
                    if field in dh: ws.cell(existing[pid],dh[field]).value = record.get(field)
                for field in conflicts[pid]:
                    if field in dh: ws.cell(existing[pid],dh[field]).value = None
    stats = dict(version=VERSION,seed_parts=len(seed_ids),parts=len(active_ids),registry_nodes=len(parts),staged_candidates=len(parts)-len(active_ids),added_parts=len(active_ids)-len(seed_ids),facts=factws.max_row-4,new_relationships=len(relationkeys),relationships=relws.max_row-4,fetched_urls=len(records),fetch_statuses=dict(Counter(r['status'] for r in records)),structured_product_pages=len(products),candidate_relationships=len(discoveries),pending_urls=len(scan.get('pending',[])),parts_with_conflicting_facts=sum(bool(v) for v in conflicts.values()),queue_states=dict(Counter(r['state'] for r in research_rows)),global_closure='OPEN',approved_relation_dangling_endpoints=0)
    tables = [
        ('28_Research_Queue',research_rows,['part_id']),
        ('29_Relation_Candidates',discoveries,['part_id_a','part_id_b','relation','source_url','target_url','review_status','automatic_ok']),
        ('30_Source_Audit',fetchrows,['source_id','url','status']),
        ('31_Catalogue_Fields',raw,['part_id','label','value','source_id','source_url','review_scope']),
        ('32_Research_Issues',issues,['part_id','kind','detail','source_url']),
        ('33_Closure_Summary',[dict(key=k,value=json.dumps(v,ensure_ascii=False) if isinstance(v,dict) else v) for k,v in stats.items()],['key','value']),
        ('34_Discovered_Parts',[p for pid,p in parts.items() if pid not in active_ids],['part_id','manufacturer','part_number']),
    ]
    for name,data,default in tables:
        ws = new_sheet(book,name,list(data[0]) if data else default,name,'조사 후보와 검증 관계는 다릅니다. 미확인·충돌·미처리 항목이 남아 있으면 전체 상태는 OPEN입니다.')
        for record in data: append_row(ws,record)
    factlast = factws.max_row
    for ws in book:
        for row in ws:
            for c in row:
                if c.data_type == 'f': c.value = re.sub(r"('"+re.escape(FACTS)+r"'!\$A\$5:\$A\$)\d+",lambda m:m.group(1)+str(factlast),c.value)
    for i,_ in rows(master): master.cell(i,11,f'=COUNTIF(\'{FACTS}\'!$A$5:$A${factlast},A{i})')
    append_row(book[META],dict(key='closed_loop_version',value=VERSION)); append_row(book[META],dict(key='global_closure',value='OPEN'))
    for key in ('parts','facts','relationships','registry_nodes','staged_candidates'): append_row(book[META],dict(key='current_'+key,value=stats[key]))
    book.worksheets[0].cell(1,1,'Etch Harness DB | closed-loop research v4')
    book.worksheets[0].cell(2,1,'전체 조사 상태 OPEN. 28_Research_Queue, 32_Research_Issues, 33_Closure_Summary에서 미완료 범위를 확인하세요. 기구호환은 전기적·공정 최종 승인이 아닙니다.')
    output.parent.mkdir(parents=True,exist_ok=True); temp = output.with_name(output.stem+'.building.xlsx')
    print('Writing workbook',len(active_ids),'active;',len(parts),'research nodes',flush=True)
    book.save(temp); book.close(); stats['formula_count'] = cache_formulas(temp)
    with ZipFile(temp) as z:
        assert z.testzip() is None
        assert not any(n.startswith(('xl/tables/','xl/drawings/','xl/charts/','xl/comments/')) for n in z.namelist())
        for name in z.namelist():
            if name.endswith(('.xml','.rels')): ET.fromstring(z.read(name))
    temp.replace(output)
    output.with_suffix('.closed_loop.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),encoding='utf-8')
    output.with_suffix('.frontier.json').write_text(json.dumps(dict(global_closure='OPEN',parts=research_rows,pending_urls=scan.get('pending',[])),ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(stats,ensure_ascii=False,indent=2))
    return stats

if __name__ == '__main__':
    parser = argparse.ArgumentParser(); parser.add_argument('--seed',default='data/harness_parts_db.seed-v3.xlsx'); parser.add_argument('--output',default='data/harness_parts_db.xlsx'); parser.add_argument('--research',default='research_scan'); args = parser.parse_args()
    build(args.seed,args.output,args.research)
