"""Targeted manufacturer-evidence patch. No replacement of existing observations."""
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import hashlib, json, re, sys
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from tools.enrich_catalog import (MASTER,FACTS,REL,SOURCES,ALIAS,META,headers,rows,extend_headers,cache_formulas,normalized_fact,norm)
from tools.build_closed_loop import append_row, REQUIRED

VERSION='2026-12-24.hmn-assembly-1'
TE='TE Connectivity'
sources={
'H6B_DRAW':('TE H6B-TS/TG/TSH/TGH drawing C-T13X00601XX000','https://www.ic-components.se/files/0d/H6B-TGH-M32.pdf','sheet 1, type 2, exact T1320060120-000 row'),
'H6B_WEB':('TE T1320060120-000 product features','https://www.te.com/en/product-T1320060120-000.html','exact product features; drawing governs entry direction'),
'HDC_FRAME':('TE Heavy Duty Connectors with Dynamic Inserts','https://my.avnet.com/wcm/connect/296c1861-d700-473e-8d2f-8c0f2b805b18/TE-Connectivity-HDC-HMN-With-Dynamic-Inserts-EN-Datasheet.pdf?CACHE=NONE&CVID=oMx4.1x&ContentCache=NONE&MOD=AJPERES','p.3 exact metal-frame table and compatibility note'),
'HMN_CLASSIC':('TE HMN Modular Series','https://www.hcytech.com.tw/uploadfiles/95/Catalog/2016-TE/07-hmn-modular-series.pdf','printed pp.202,213,221,223,232; module frame and dummy drawings'),
'DM_WEB':('TE T3110009902-000 product features','https://www.te.com/ja/product-T3110009902-000.html','exact product, blank insert, zero positions'),
'GLAND_TABLE':('TE Dynamic Series Connectors 2024','https://static.dajiqun.com/product-medias/te-connectivity-amp-connectors/1318986-6/659521-19785964.pdf','p.129 metal gland table exact DLX-20-M row'),
'GLAND_WEB':('TE T3609200102-000 product features','https://www.te.com/en/product-T3609200102-000.html','exact product features, M20 x 1.5'),
'GLAND_FIT':('TE T3609200102-000 manufacturer product datasheet','https://www.farnell.com/datasheets/3410044.pdf','p.2 Compatible Parts: exact T1320060120-000')
}
def sid(key):return 'HMN_PATCH_'+key
def url(key):return sources[key][1]
def loc(key):return sources[key][2]
def main():
    path=Path('data/harness_parts_db.xlsx')
    oldhash=hashlib.sha256(path.read_bytes()).hexdigest()
    b=load_workbook(path)
    m,f,r,sw,aw,q,issues=(b[n] for n in (MASTER,FACTS,REL,SOURCES,ALIAS,'28_Research_Queue','32_Research_Issues'))
    meta=b[META];version={x['key']:x['value'] for _,x in rows(meta)}
    if version.get('hmn_assembly_version')==VERSION:
        print('Already installed');b.close();return
    base_stats=json.loads(path.with_suffix('.closed_loop.json').read_text(encoding='utf-8'))
    active={x['part_id']:(i,x) for i,x in rows(m)}
    index=defaultdict(set)
    for pid,(_,x) in active.items():index[norm(x['manufacturer'],x['part_number'])].add(pid)
    for _,x in rows(aw):
        if x.get('identity_status')=='CATALOG_ALIAS_CONFIRMED' and x.get('source_url'):
            index[norm(x['manufacturer'],x['alias'])].add(x['part_id'])
    def resolve(pn,optional=False):
        ids=index[norm(TE,pn)]
        if not ids and optional:return None
        if len(ids)!=1:raise ValueError('Missing or ambiguous TE identity: '+pn+': '+str(ids))
        return next(iter(ids))
    hc={}
    def put(w,i,record):
        if w.title not in hc:hc[w.title]={h:j for j,h in enumerate(headers(w),1)}
        for k,v in record.items():
            if k not in hc[w.title]:continue
            c=w.cell(i,hc[w.title][k]);c.value=v
            if isinstance(v,str):c.data_type='s'
    seen_sources={x['source_id'] for _,x in rows(sw)}
    for key,(title,u,location) in sources.items():
        if sid(key) not in seen_sources:append_row(sw,dict(source_id=sid(key),manufacturer=TE,title=title,url=u,scope='MANUFACTURER_EVIDENCE',location=location,checked_on='2026-12-24',verification_note='Manufacturer product pages or manufacturer-authored drawings/tables. PDF page text checked; image retrieval unavailable. No electrical/process approval.'))
    grouped=defaultdict(list);keys=set()
    for _,x in rows(f):
        if x.get('source_url') and x.get('evidence_scope') in {'EXACT_PRODUCT','CATALOG_TABLE'}:
            grouped[x['part_id'],x['field']].append(x)
            keys.add((x['part_id'],x['field'],normalized_fact(x['value'],x['field']),x['source_url']))
    affected=set()
    def fact(pid,field,value,key,condition=''):
        x=active[pid][1]
        k=(pid,field,normalized_fact(value,field),url(key))
        if k in keys:return
        unit=next((u for suf,u in [('_mm2','mm2'),('_mm','mm'),('_A','A'),('_V','V'),('_C','C')] if field.endswith(suf)),'')
        record=dict(part_id=pid,manufacturer=TE,part_number=x['part_number'],field=field,value=value,value_text=str(value),value_number=value if isinstance(value,(int,float)) else None,unit=unit,evidence_scope='EXACT_PRODUCT' if key.endswith('_WEB') or key=='H6B_DRAW' else 'CATALOG_TABLE',condition=condition or loc(key),source_id=sid(key),source_url=url(key),engineering_approval='NOT_REVIEWED')
        append_row(f,record);grouped[pid,field].append(record);keys.add(k);affected.add(pid)
    def alias(pid,code,key):
        k=norm(TE,code)
        if index[k] and index[k]!={pid}:raise ValueError('Alias collision '+code)
        if not index[k]:
            append_row(aw,dict(part_id=pid,manufacturer=TE,alias=code,canonical_part_number=active[pid][1]['part_number'],identity_status='CATALOG_ALIAS_CONFIRMED',source_id=sid(key),source_url=url(key),source_location=loc(key)))
            index[k].add(pid)
    def describe(pid,category,family,key):
        i,x=active[pid]
        x.update(category=category,family=family,evidence_status='PARTIAL_CATALOG_VERIFIED',application_catalog_url=url(key))
        put(m,i,x);affected.add(pid)
    hood,dummy,gland,frame,insert,pin=map(resolve,('H6B-TG-M20','HMN-DM','DLX-20-M','H6BN-T2-F-HD','HMN-004-F','CMF-2.5'))
    describe(hood,'HOOD','H6B enclosure','H6B_DRAW')
    alias(hood,'T1320060120-000','H6B_DRAW')
    for name,value in dict(shell_size='H6B',entry='TOP',thread_nominal='M20',dimension_a_mm=44,dimension_b_mm=27,length_mm=60,width_mm=43,height_mm=60,construction='LOW',mounting_thread='M3',mounting_hole_count=4).items():fact(hood,name,value,'H6B_DRAW')
    fact(hood,'catalog_web_entry_note','BOTTOM','H6B_WEB','Website label differs from controlled drawing TYPE 2 TOP ENTRY; retain as note, drawing governs mounting direction.')
    fact(hood,'material','DIE CAST ALUMINUM','H6B_WEB')
    append_row(issues,dict(part_id=hood,kind='SOURCE_LABEL_DISCREPANCY',detail='TE exact product web lists Bottom; controlled drawing TYPE2 says TOP. Drawing used for design; confirm revision if direction is critical.',source_url=url('H6B_DRAW')+' | '+url('H6B_WEB')))
    describe(dummy,'INSERT','HMN dummy module','DM_WEB')
    alias(dummy,'T3110009902-000','DM_WEB')
    fact(dummy,'positions',0,'DM_WEB')
    fact(dummy,'module_role','DUMMY','DM_WEB')
    for name,value in dict(module_slots=1,width_mm=14.6,height_mm=31.5,length_mm=34.4).items():fact(dummy,name,value,'HMN_CLASSIC','printed p.232 exact HMN-DM drawing')
    # No contact gender or crimp specification is invented for a blank insert.
    describe(gland,'GLAND','HDC metal gland','GLAND_TABLE')
    alias(gland,'T3609200102-000','GLAND_WEB')
    fact(gland,'thread_nominal','M20','GLAND_TABLE')
    if not grouped[gland,'thread']:fact(gland,'thread','M20 X 1.5','GLAND_WEB')
    for name,value in dict(clamp_min_mm=6,clamp_max_mm=12,temp_min_C=-40,temp_max_C=100).items():fact(gland,name,value,'GLAND_TABLE')
    alias(frame,'T2070064201-002','HDC_FRAME')
    for name,value in dict(dimension_a_mm=44,dimension_b_mm=51).items():fact(frame,name,value,'HDC_FRAME')
    # Reuse existing exact catalogue contacts; never mark a nominal conductor
    # size as an independently verified complete crimp interval.
    module_ids={}
    for size in ('004','012','017'):
        for suffix in ('M','F'):
            pid=resolve('HMN-'+size+'-'+suffix)
            module_ids[size,suffix]=pid
            fact(pid,'module_slots',1,'HMN_CLASSIC','printed pp.202,213,221,223: conventional single-module inserts')
            fact(pid,'module_role','ACTIVE','HMN_CLASSIC')
    scopes={'FRAME_HOOD':'MOUNTS_FRAME','MODULE_FRAME':'MOUNTS_MODULE','DUMMY_FRAME':'MOUNTS_MODULE','GLAND_HOOD':'USES_GLAND'}
    existing={(frozenset((x.get('part_id_a'),x.get('part_id_b'))),x.get('decision_scope'),x.get('mechanical_decision')) for _,x in rows(r) if x.get('rule_schema') in {'MECHANICAL_V3','MECHANICAL_V4'}}
    rel_added=0
    def relation(a,z,scope,key,note,location=None):
        nonlocal rel_added
        signature=(frozenset((a,z)),scope,'OK')
        if signature in existing:return
        pa,pz=active[a][1],active[z][1]
        rid='HMN_'+hashlib.sha256(('|'.join(sorted((a,z)))+'|'+scope).encode()).hexdigest()[:14].upper()
        append_row(r,dict(relation_id=rid,manufacturer_a=TE,entity_a=pa['part_number'],manufacturer_b=TE,entity_b=pz['part_number'],part_id_a=a,part_id_b=z,relation_type=scopes[scope],scope='EXACT_PN_INTERFACE',evidence_status='CATALOG_VERIFIED',catalog_decision='OK',conditions=note,source_id=sid(key),source_url=url(key),source_location=location or loc(key),engineering_approval='NOT_REVIEWED',automatic_ok=1,rule_schema='MECHANICAL_V4',decision_scope=scope,mechanical_decision='OK',required_context_json='{}',basis_type='MANUFACTURER_TABLE'))
        existing.add(signature);affected.update((a,z));rel_added+=1
    for shell,n,stem,regular in [('H6B',2,'006','H6BN-T2'),('H10B',3,'010','H10BN-T3'),('H16B',4,'016','H16BN-T4'),('H24B',6,'024','H24BN-T6'),('H10A',1,'910','H10A-T1')]:
        for suffix,digit in [('M','1'),('F','2')]:
            hd=resolve('T207'+stem+'4'+digit+'01-002',optional=True)
            normal=resolve(regular+'-'+suffix,optional=True)
            for pid in (hd,normal):
                if pid is None:continue
                relation(dummy,pid,'DUMMY_FRAME','HDC_FRAME' if pid==hd else 'HMN_CLASSIC','Blank HMN insert occupies one module slot. Conventional HMN inserts accepted by HD frame; actual remaining slot layout separate. Dummy identity and dimensions: '+url('HMN_CLASSIC'))
                if shell=='H6B':
                    relation(pid,hood,'FRAME_HOOD','HDC_FRAME' if pid==hd else 'HMN_CLASSIC','H6B frame and H6B enclosure mounting interface. Hood exact controlled drawing: '+url('H6B_DRAW')+'. Cable bend and assembly clearance separately verified.')
            if hd is not None:
                for size in ('004','012','017'):
                    relation(module_ids[size,suffix],hd,'MODULE_FRAME','HDC_FRAME','Conventional same-side HMN module permitted on Dynamic HMN frame, manufacturer p.3 note. One module mounting only.')
    relation(gland,hood,'GLAND_HOOD','GLAND_FIT','Manufacturer exact compatible parts listing: T3609200102-000 and T1320060120-000. M20 mounting only; cable OD 6-12 mm, sealing, torque and actual cable separately verified.')
    # Preserve old evidence, recompute all touched display and research records.
    per=defaultdict(dict);conf=defaultdict(set)
    for (pid,field),fs in grouped.items():
        values={normalized_fact(x['value'],field) for x in fs if x['value'] not in (None,'')}
        if len(values)>1:conf[pid].add(field)
        elif len(values)==1:
            kind,val=next(iter(values));per[pid][field]=','.join(map(str,val)) if kind=='awg' else val
    pos=Counter()
    for _,x in rows(r):
        if x.get('automatic_ok')==1:pos[x['part_id_a']]+=1;pos[x['part_id_b']]+=1
    qr={x['part_id']:i for i,x in rows(q)}
    for pid in affected:
        i,x=active[pid]
        required=['module_role','module_slots','positions'] if pid==dummy else REQUIRED.get(x['category'],['manufacturer_specification'])
        missing=[k for k in required if k not in per[pid]]
        state='CONFLICT_REVIEW' if conf[pid] else 'SOURCE_REQUIRED' if not per[pid] else 'PARTIAL_SPECS' if missing else 'SPEC_FIELDS_PRESENT'
        updates=dict(mandatory_missing=', '.join(missing),research_state_v4=state)
        x.update(updates);put(m,i,updates)
        put(q,qr[pid],dict(state=state,field_count=len(per[pid]),missing_fields=', '.join(missing),conflicts=', '.join(sorted(conf[pid])),reviewed_positive_relations=pos[pid],source_url=x.get('application_catalog_url') or x.get('catalog_url'),next_action='Check actual module quantities/layout, crimp/tool, cable/clearance and electrical conditions as applicable. Outgoing catalogue research remains open.'))
    for categories,name in [({'INSERT'},'04_커넥터'),({'CONTACT'},'05_핀접점'),({'FRAME','HOOD','GLAND'},'06_기구글랜드')]:
        w=b[name];ids=[pid for pid in affected if active[pid][1]['category'] in categories]
        extend_headers(w,sorted({k for pid in ids for k in per[pid]}))
        hc.pop(name,None)
        old={x['part_id']:i for i,x in rows(w)}
        for pid in ids:
            record={**active[pid][1],**per[pid],**{k:None for k in conf[pid]}}
            if pid in old:put(w,old[pid],record)
            else:append_row(w,record)
    # Reconcile any obsolete dummy detail rows without deleting original source.
    # Runtime master category is authoritative; details carry the same metadata.
    for w in (b['04_커넥터'],b['05_핀접점'],b['06_기구글랜드'],b['07_전선열전대']):
        for i,x in rows(w):
            if x['part_id']==dummy:put(w,i,{'category':'INSERT','family':'HMN dummy module','research_state_v4':active[dummy][1]['research_state_v4']})
    factlast=f.max_row
    for w in b:
        for rr in w:
            for c in rr:
                if c.data_type=='f':c.value=re.sub(r"('"+re.escape(FACTS)+r"'!\$A\$5:\$A\$)\d+",lambda g:g[1]+str(factlast),c.value)
    queue=[x for _,x in rows(q)]
    stats=dict(base_stats)
    stats.update(facts=len(rows(f)),relationships=len(rows(r)),parts=len(active),new_relationships=base_stats['new_relationships']+rel_added,parts_with_conflicting_facts=sum(bool(v) for v in conf.values()),queue_states=dict(Counter(x['state'] for x in queue)),hmn_added_facts=len(rows(f))-base_stats['facts'],hmn_added_relationships=rel_added,hmn_assembly_version=VERSION)
    for w in (meta,b['33_Closure_Summary']):
        old={x['key']:i for i,x in rows(w)}
        vals={**stats,'current_facts':stats['facts'],'current_relationships':stats['relationships'],'label_reconciliation_version':VERSION}
        for k,v in vals.items():
            if isinstance(v,dict):v=json.dumps(v,ensure_ascii=False)
            if k in old:put(w,old[k],dict(value=v))
            else:append_row(w,dict(key=k,value=v))
    frontier=json.loads(path.with_suffix('.frontier.json').read_text(encoding='utf-8'))
    frontier['parts']=queue
    tmp=path.with_name('hmn-patched.xlsx');b.save(tmp);b.close()
    stats['formula_count']=cache_formulas(tmp)
    with ZipFile(tmp) as z:
        assert z.testzip() is None
        assert not any(n.startswith(('xl/tables/','xl/drawings/','xl/charts/','xl/comments/')) for n in z.namelist())
        for n in z.namelist():
            if n.endswith(('.xml','.rels')):ET.fromstring(z.read(n))
    tmp.replace(path)
    path.with_suffix('.closed_loop.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),encoding='utf-8')
    path.with_suffix('.frontier.json').write_text(json.dumps(frontier,ensure_ascii=False,indent=2),encoding='utf-8')
    ap=Path('apppaths.py');code=ap.read_text(encoding='utf-8')
    if oldhash not in code:
        ap.write_text(code.replace('REPAIR_DB_SHA256 = frozenset({','REPAIR_DB_SHA256 = frozenset({\n    # Exact unedited pass3 distribution; preserve a backup on upgrade.\n    "'+oldhash+'",',1),encoding='utf-8')
    print(json.dumps(stats,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
