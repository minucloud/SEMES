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

VERSION='2026-12-24.harting-catalogue-1'
MAKER='HARTING'
G='https://www.tti.com/content/dam/ttiinc/manufacturers/harting/doc/harting-han-modular-selection-guide.pdf'
M='https://b2b.harting.com/files/livebooks/en/PRD0200000100024/downloads/livebook.pdf'
H='https://b2b.harting.com/files/livebooks/en/PRD0200000100037/downloads/'
A='https://b2b.harting.com/files/livebooks/en/PRD0200000100106/downloads/'
sources={
'FRAME':('Han-Modular selection guide',G+'#page=3','pp.3-4: frame roster, standard Han B housing selection'),
'OLD_FRAME':('Han-Modular hinged frames','https://b2b.harting.com/files/livebooks/en/PRD0200000100163/downloads/livebook.pdf#page=49','p.49 exact standard frame table (M/F columns)'),
'MODULE':('Han-Modular selection guide',G+'#page=7','p.7 exact modules, contact systems and slots'),
'AXIAL':('Han-Modular selection guide',G+'#page=6','p.6 axial screw module table'),
'C40':('Han 40 A module and Han C contacts',M+'#page=37','Han 06.35-37 contact roster'),
'CD':('Han CD module and contacts',M+'#page=44','Han 06.43-45 exact contact roster'),
'3A':('Han 3 A insert selection',A+'11.pdf','Exact male/female insert table'),
'Q':('Han Q insert selection',A+'livebook.pdf#page=12','Page 12: exact male/female insert table'),
'Q7':('Han Q 7/0 crimp and Han D contacts','https://b2b.harting.com/files/livebooks/en/PRD0200000100031/downloads/livebook.pdf#page=28','Page 28: exact male/female insert and silver contact roster'),
'EE':('Han EE module and Han E contacts',M+'#page=60','Han 06.60: exact 8-position insert and silver contact roster'),
'SHELL3':('Han 3 A metal hoods/housings','https://b2b.harting.com/files/livebooks/en/PRD0200000100163/downloads/livebook.pdf#page=35','Page 35: exact 3 A metal enclosure roster'),
'HOOD3A':('Han A hoods',H+'5.pdf','Han 3 A standard hoods, shell size'),
'HSB':('Han HsB 6 screw inserts','https://b2b.harting.com/files/livebooks/en/PRD0200000100025/downloads/livebook.pdf#page=4','Han 07.4: male/female screw inserts, size 16 B, 1.5-6 mm2, 1.2 Nm'),
'GLAND':('Han CGM-M cable glands','https://b2b.harting.com/files/livebooks/en/PRD0200000100038/downloads/19.pdf','Metric gland article and clamping table'),
'RJ45':('Han 3 A RJ45 preLink assembly','https://b2b.harting.com/files/livebooks/en/PRD0200000100137/downloads/77.pdf','Component 2 housing and component 3 gland list')}
def sid(k):return 'HRT_'+k
def url(k):return sources[k][1]
def loc(k):return sources[k][2]
def main():
    path=Path('data/harness_parts_db.xlsx')
    oldhash=hashlib.sha256(path.read_bytes()).hexdigest()
    b=load_workbook(path)
    m,f,r,sw,q,issues=(b[n] for n in (MASTER,FACTS,REL,SOURCES,'28_Research_Queue','32_Research_Issues'))
    meta=b[META];version={x['key']:x['value'] for _,x in rows(meta)}
    if version.get('harting_catalogue_version')==VERSION:
        print('Already installed');b.close();return
    base_stats=json.loads(path.with_suffix('.closed_loop.json').read_text(encoding='utf-8'))
    active={x['part_id']:(i,x) for i,x in rows(m)}
    index={str(x['part_number']):pid for pid,(_,x) in active.items() if x['manufacturer']==MAKER}
    old_count=len(index);old_ids=set(index.values())
    old_facts=sum(x.get('part_id') in old_ids for _,x in rows(f))
    old_rels=sum(x.get('manufacturer_a')==MAKER and x.get('manufacturer_b')==MAKER for _,x in rows(r))
    staged={str(x['part_number']) for _,x in rows(b['34_Discovered_Parts']) if x['manufacturer']==MAKER}
    hc={}
    def put(w,i,record):
        if w.title not in hc:hc[w.title]={h:j for j,h in enumerate(headers(w),1)}
        for k,v in record.items():
            if k not in hc[w.title]:continue
            c=w.cell(i,hc[w.title][k]);c.value=v
            if isinstance(v,str):c.data_type='s'
    seen_sources={x['source_id'] for _,x in rows(sw)}
    def source(k,title,u,location):
        sources[k]=(title,u,location)
        if sid(k) not in seen_sources:
            append_row(sw,dict(source_id=sid(k),manufacturer=MAKER,title=title,url=u,scope='MANUFACTURER_EVIDENCE',location=location,checked_on='2026-12-24',verification_note='Exact public product snapshot or manufacturer table. Not a live configurator export. Mechanical interface only.'))
            seen_sources.add(sid(k))
    for k,(t,u,l) in list(sources.items()):source(k,t,u,l)
    grouped=defaultdict(list);keys=set()
    for _,x in rows(f):
        if x.get('source_url') and x.get('evidence_scope') in {'EXACT_PRODUCT','CATALOG_TABLE'}:
            grouped[x['part_id'],x['field']].append(x)
            keys.add((x['part_id'],x['field'],normalized_fact(x['value'],x['field']),x['source_url']))
    affected=set();new_ids=set()
    def fact(pid,field,value,key,condition=''):
        if value is None or value=='':return
        x=active[pid][1];v=normalized_fact(value,field)
        prior={normalized_fact(z['value'],field) for z in grouped[pid,field] if z['value'] not in (None,'')}
        if prior and v not in prior and field in {'termination','thread_nominal','entry','mounting_type'}:
            canon=lambda s:re.sub(r'[^A-Z0-9]','',str(s).upper().replace(' TERMINATION',''))
            if canon(value) in {canon(z['value']) for z in grouped[pid,field]}:
                field='manufacturer_'+field+'_label';v=normalized_fact(value,field)
        k=(pid,field,v,url(key))
        if k in keys:return
        unit=next((u for suf,u in [('_mm2','mm2'),('_mm','mm'),('_A','A'),('_V','V'),('_C','C')] if field.endswith(suf)),'')
        record=dict(part_id=pid,manufacturer=MAKER,part_number=x['part_number'],field=field,value=value,value_text=str(value),value_number=value if isinstance(value,(int,float)) else None,unit=unit,evidence_scope='EXACT_PRODUCT' if key.startswith('WEB_') else 'CATALOG_TABLE',condition=condition or loc(key),source_id=sid(key),source_url=url(key),engineering_approval='NOT_REVIEWED')
        append_row(f,record);grouped[pid,field].append(record);keys.add(k);affected.add(pid)
    def part(pn,category,family,key,**facts):
        assert re.fullmatch(r'\d{11}',pn),pn
        if pn not in index:
            if pn in staged:raise ValueError('Staged identity requires reconciliation: '+pn)
            pid='HRT-'+hashlib.sha256((MAKER+'|'+pn).encode()).hexdigest()[:10].upper()
            if pid in active:raise ValueError('part ID collision')
            x=dict(part_id=pid,manufacturer=MAKER,part_number=pn,category=category,family=family,origin='CATALOG_CANDIDATE',evidence_status='PARTIAL_CATALOG_VERIFIED',pdf_count_lower=0,pdf_count_upper=0,usage_note='Catalogue addition; not observed company usage.',risk_priority='P2',catalog_url=url(key),catalog_link_scope='CATALOG_TABLE',engineering_approval='NOT_REVIEWED',application_catalog_url=url(key),closure_complete_v4=0)
            i=append_row(m,x);active[pid]=(i,x);index[pn]=pid;new_ids.add(pid)
        pid=index[pn];i,x=active[pid]
        x.update(category=category,family=family,evidence_status='CATALOG_VERIFIED' if x.get('evidence_status')=='CATALOG_VERIFIED' else 'PARTIAL_CATALOG_VERIFIED',application_catalog_url=url(key))
        put(m,i,{k:v for k,v in x.items() if k!='spec_field_count'});affected.add(pid)
        for field,value in facts.items():fact(pid,field,value,key)
        return pid
    archived=json.loads(Path('data/harting_product_evidence_20261224.json').read_text(encoding='utf-8'))
    assert len(archived)==79 and len({p['pn'] for p in archived})==79
    for p in archived:
        pid=index[p['pn']];i,x=active[pid];k='WEB_'+p['pn']
        source(k,p['title'],p['url'],'Archived manufacturer page; exact article number')
        cat=p['category'] if p['category']!='UNCLASSIFIED' else x['category']
        # Do not flatten existing precise family identities.
        part(p['pn'],cat,x.get('family') or p['family'],k,**p['facts'])
    scopes={'CONTACT_FIT':'USES_CONTACT','MATING_INTERFACE':'MATES_WITH','HARTING_MODULE_FRAME':'MOUNTS_MODULE','DUMMY_FRAME':'MOUNTS_MODULE','FRAME_HOOD':'MOUNTS_FRAME','INSERT_ENCLOSURE':'FITS_INSERT','GLAND_HOOD':'USES_GLAND'}
    existing={(frozenset((x.get('part_id_a'),x.get('part_id_b'))),x.get('decision_scope')) for _,x in rows(r) if x.get('rule_schema') in {'MECHANICAL_V3','MECHANICAL_V4'}}
    rel_added=0
    def relation(a,z,scope,key,note):
        nonlocal rel_added
        a,z=index[a],index[z];signature=(frozenset((a,z)),scope)
        if signature in existing:return
        pa,pz=active[a][1],active[z][1]
        rid='HRT_'+hashlib.sha256(('|'.join(sorted((a,z)))+'|'+scope).encode()).hexdigest()[:14].upper()
        append_row(r,dict(relation_id=rid,manufacturer_a=MAKER,entity_a=pa['part_number'],manufacturer_b=MAKER,entity_b=pz['part_number'],part_id_a=a,part_id_b=z,relation_type=scopes[scope],scope='EXACT_PN_INTERFACE',evidence_status='CATALOG_VERIFIED',catalog_decision='OK',conditions=note,source_id=sid(key),source_url=url(key),source_location=loc(key),engineering_approval='NOT_REVIEWED',automatic_ok=1,rule_schema='MECHANICAL_V4',decision_scope=scope,mechanical_decision='OK',required_context_json='{}',basis_type='MANUFACTURER_TABLE'))
        existing.add(signature);affected.update((a,z));rel_added+=1
    frames=[]
    for size,cap,stem in [('6 B',2,'006'),('10 B',3,'010'),('16 B',4,'016'),('24 B',6,'024')]:
        for fam,k,codes in [('Han-Modular hinged frame plus','FRAME',('0361','0371')),('Han-Modular hinged frame','OLD_FRAME',('0303','0313'))]:
            for side,code in zip(('PIN','SOCKET'),codes):
                pn='0914'+stem+code
                part(pn,'FRAME',fam,k,shell_size=size,module_capacity=cap,frame_side=side)
                frames.append((pn,side,cap,size))
    dummy='09140009950'
    part(dummy,'INSERT','Han-Modular dummy module','MODULE',module_slots=1,module_role='DUMMY',positions=0)
    modules=[]
    for male,female,fam,n,slots,k,contact in [
        ('09140023002','09140023102','Han 40 A',2,1,'C40','C10'),
        ('09140033001','09140033101','Han C',3,1,'MODULE','C6'),
        ('09140043041','09140043141','Han CC',4,1,'MODULE','C6'),
        ('09140073001','09140073101','Han CD',7,1,'CD','CD'),
        ('09140063001','09140063101','Han E',6,1,'MODULE','E'),
        ('09140063041','09140063141','Han E Protected',6,1,'MODULE','E'),
        ('09140083001','09140083101','Han EE',8,1,'EE','E'),
        ('09140203001','09140203101','Han EEE',20,2,'MODULE','E'),
        ('09140123002','09140123102','Han DD',12,1,'MODULE','D'),
        ('09140173001','09140173101','Han DDD',17,1,'MODULE','D'),
        ('09140363002','09140363102','Han DD double',36,2,'MODULE','D'),
        ('09140423001','09140423101','Han DD Quad',42,2,'MODULE','D')]:
        for pn,sex in ((male,'PIN'),(female,'SOCKET')):
            part(pn,'INSERT',fam,k,positions=n,contact_gender=sex,module_slots=slots,module_role='ACTIVE',termination='CRIMP')
            modules.append((pn,sex,slots,contact,k))
        relation(male,female,'MATING_INTERFACE',k,'Exact male/female module row; mechanical mating interface. Actual frame orientation, module layout, coding and load separate.')
    for male,female,lo,hi in [('09140022601','09140022701',2.5,8),('09140022602','09140022702',6,10)]:
        for pn,sex in ((male,'PIN'),(female,'SOCKET')):
            part(pn,'INSERT','Han 40 A axial','AXIAL',positions=2,contact_gender=sex,module_slots=1,module_role='ACTIVE',termination='AXIAL SCREW',wire_min_mm2=lo,wire_max_mm2=hi)
            modules.append((pn,sex,1,None,'AXIAL'))
        relation(male,female,'MATING_INTERFACE','AXIAL','Exact axial-screw male/female row; actual wire size and torque separate.')
    for fr,side,cap,size in frames:
        relation(dummy,fr,'DUMMY_FRAME','MODULE','Neutral filler occupies one slot; actual module occupancy separate.')
        for pn,sex,slots,contact,k in modules:
            if side==sex and slots<=cap:
                relation(pn,fr,'HARTING_MODULE_FRAME','FRAME',size+' frame '+str(cap)+' slots; exact module uses '+str(slots)+' slot(s); same-side roster '+url(k)+'. Total occupancy and mating layout separate.')
    for sex,stem in [('PIN','61'),('SOCKET','62')]:
        for suffix,mm,awg,strip in [('04',1.5,16,9.5),('05',2.5,14,9.5),('07',4,12,9.5),('08',6,10,9.5),('09',10,8,12)]:
            part('0932000'+stem+suffix,'CONTACT','Han C','C40',contact_gender=sex,termination='CRIMP',plating='SILVER',wire_nominal_mm2=mm,wire_awg_set=str(awg),strip_length_mm=strip)
    c={'PIN':['093200061'+s for s in ('04','05','07','08','09')],'SOCKET':['093200062'+s for s in ('04','05','07','08','09')]}
    d={'PIN':['091500061'+s for s in ('04','03','05','02','01','06')],'SOCKET':['091500062'+s for s in ('04','03','05','02','01','06')]}
    for sex,stem in [('PIN','61'),('SOCKET','62')]:
        for suffix,mm in [('06',3),('07',4)]:
            part('0933000'+stem+suffix,'CONTACT','Han E','EE',contact_gender=sex,termination='CRIMP',plating='SILVER',wire_nominal_mm2=mm,wire_awg_set='12',strip_length_mm=7.5)
    e={'PIN':['093300061'+s for s in ('27','21','14','05','04','02','06','07')],'SOCKET':['093300062'+s for s in ('27','20','14','05','04','02','06','07')]}
    for pn,sex,_,fam,k in modules:
        choices={'C10':c[sex],'C6':c[sex][:-1],'CD':c[sex][:-1]+d[sex],'E':e[sex],'D':d[sex]}.get(fam,[])
        for contact in choices:
            note='Exact manufacturer contact system and size table; contact retention only; wire, insulation and tool separate.'
            if fam=='CD':note+=' Han C: 3 power positions; Han D: 4 signal positions.'
            if fam=='E':note+=' Exact silver contact roster: '+url('EE')+'.'
            if fam=='C6':note+=' Han C contact table: '+url('C40')+'.'
            relation(pn,contact,'CONTACT_FIT',k,note)
    monobloc=[]
    for male,female,fam,n,term,k in [
        ('09200032611','09200032711','Han 3 A',3,'SCREW','3A'),
        ('09200032633','09200032733','Han 3 A quick lock',3,'QUICK LOCK','3A'),
        ('09200032634','09200032734','Han 3 A quick lock',3,'QUICK LOCK','3A'),
        ('09200042611','09200042711','Han 4 A',4,'SCREW','3A'),
        ('09200042633','09200042733','Han 4 A quick lock',4,'QUICK LOCK','3A'),
        ('09200042634','09200042734','Han 4 A quick lock',4,'QUICK LOCK','3A'),
        ('09360083001','09360083101','Han 8 D',8,'CRIMP','3A'),
        ('09360082632','09360082732','Han 8 D quick lock',8,'QUICK LOCK','3A'),
        ('09120053001','09120053101','Han Q 5/0',5,'CRIMP','Q'),
        ('09120052633','09120052733','Han Q 5/0 quick lock',5,'QUICK LOCK','Q'),
        ('09120052634','09120052734','Han Q 5/0 quick lock',5,'QUICK LOCK','Q'),
        ('09120073001','09120073101','Han Q 7/0',7,'CRIMP','Q'),
        ('09120123001','09120123101','Han Q 12/0',12,'CRIMP','Q'),
        ('09120213001','09120213101','Han Q High Density',21,'CRIMP','Q')]:
        for pn,sex in ((male,'PIN'),(female,'SOCKET')):
            part(pn,'INSERT',fam,k,positions=n,contact_gender=sex,shell_size='3 A',termination=term)
            monobloc.append(pn)
        relation(male,female,'MATING_INTERFACE',k,'Exact male/female row; installed coding, PE and pin assignments separately verified.')
    for pn,sex in [('09120073001','PIN'),('09120073101','SOCKET')]:
        for contact in d[sex]:relation(pn,contact,'CONTACT_FIT','Q7','Exact Han Q 7/0 silver Han D contact table. Check actual wire and crimp separately.')
    monobloc+=['09120053004','09120053104']
    part('09200030301','HOUSING','Han 3 A metal bulkhead','SHELL3',shell_size='3 A')
    for pn in monobloc:
        for enc in ['09200030301','19200031750']:
            relation(pn,enc,'INSERT_ENCLOSURE','SHELL3','Standard 3 A insert mounting interface; enclosure table and insert sizes; verify actual orientation, PE, clearance and sealing.')
    for pn in monobloc:
        for enc in ['19200031440','19200031445','19200031640','19200031645','09200030420','09200030427']:
            relation(pn,enc,'INSERT_ENCLOSURE','HOOD3A','Standard 3 A insert mounting interface; special Han-Brid hood excluded. Insert table: '+url('3A')+'. Verify PE, clearance and sealing.')
    for fr,side,cap,size in frames:
        for enc in {'6 B':['09300060442','09300060443','09300060543'],'16 B':['09300160520']}.get(size,[]):
            relation(fr,enc,'FRAME_HOOD','FRAME','Standard Han B '+size+' frame mounting selection. Actual module clearance, locking and PE separate.')
    for pn,sex in [('09310062601','PIN'),('09310062701','SOCKET')]:
        part(pn,'INSERT','Han HsB 6 screw','HSB',positions=6,contact_gender=sex,shell_size='16 B',termination='SCREW',plating='SILVER',wire_min_mm2=1.5,wire_max_mm2=6,clamping_screw_torque_Nm=1.2)
        relation(pn,'09300160520','INSERT_ENCLOSURE','HSB','Han HsB 6 size 16 B and standard Han B 16 B hood; mounting interface only.')
    relation('09310062601','09310062701','MATING_INTERFACE','HSB','Exact Han HsB 6 screw male/female row. Coding, PE and electrical limits separately checked.')
    for suffix,nom,lo,hi in [
        ('5080',20,5,9),('5081',20,5,12),('5082',20,6,12),('5084',20,10,14),
        ('5090',25,9,16),('5091',25,9,18),('5092',25,13,18),
        ('5094',32,13,20),('5095',32,13,25),('5096',32,18,25),
        ('5097',40,20,26),('5099',40,20,32),('5098',40,22,32),('5086',50,32,38)]:
        facts=dict(thread_nominal='M'+str(nom),clamp_min_mm=lo,clamp_max_mm=hi)
        if nom in (20,25):facts['thread']='M'+str(nom)+' X 1.5'
        part('1900000'+suffix,'GLAND','Han CGM-M','GLAND',**facts)
    fact(index['19200031443'],'thread_nominal','M20','RJ45')
    for suffix in ('5080','5081','5082','5084'):
        relation('19200031443','1900000'+suffix,'GLAND_HOOD','RJ45','Explicit assembly components 2 and 3; M20 entry. Actual cable OD, seal selection and torque separate.')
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
        required=['module_role','module_slots','positions'] if pid==index[dummy] else REQUIRED.get(x['category'],['manufacturer_specification'])
        missing=[k for k in required if k not in per[pid]]
        state='CONFLICT_REVIEW' if conf[pid] else 'SOURCE_REQUIRED' if not per[pid] else 'PARTIAL_SPECS' if missing else 'SPEC_FIELDS_PRESENT'
        updates=dict(mandatory_missing=', '.join(missing),research_state_v4=state)
        x.update(updates);put(m,i,updates)
        update=dict(state=state,field_count=len(per[pid]),missing_fields=', '.join(missing),conflicts=', '.join(sorted(conf[pid])),reviewed_positive_relations=pos[pid],source_url=x.get('application_catalog_url') or x.get('catalog_url'),next_action='Check actual wire, tool, coding, layout, cable OD and electrical conditions. Dynamic matching list not exhaustively retrieved; research remains open.')
        if pid in qr:put(q,qr[pid],update)
        else:append_row(q,dict(part_id=pid,manufacturer=MAKER,part_number=x['part_number'],active_database=1,origin=x['origin'],graph_depth=1,candidate_relations=0,outgoing_review_complete=0,closure_complete=0,**update))
        put(m,i,dict(mechanical_coverage_status='SCOPED_RELATION_AVAILABLE' if pos[pid] else 'NO_V3_POSITIVE_RELATION'))
        if conf[pid]:append_row(issues,dict(part_id=pid,kind='SPECIFICATION_CONFLICT_REVIEW',detail='Multiple sourced values: '+', '.join(sorted(conf[pid])),source_url=x.get('application_catalog_url')))
    for categories,name in [({'INSERT','CONNECTOR'},'04_커넥터'),({'CONTACT'},'05_핀접점'),({'FRAME','HOOD','HOUSING','GLAND','CAP','CODING_PIN'},'06_기구글랜드')]:
        w=b[name];ids=[pid for pid in affected if active[pid][1]['category'] in categories]
        extend_headers(w,sorted({k for pid in ids for k in per[pid]}))
        hc.pop(name,None)
        old={x['part_id']:i for i,x in rows(w)}
        for pid in ids:
            record={**active[pid][1],**per[pid],**{k:None for k in conf[pid]}}
            if pid in old:put(w,old[pid],record)
            else:append_row(w,record)
    factlast=f.max_row
    for w in b:
        for rr in w:
            for c in rr:
                if c.data_type=='f':c.value=re.sub(r"('"+re.escape(FACTS)+r"'!\$A\$5:\$A\$)\d+",lambda g:g[1]+str(factlast),c.value)
    for pid,(i,x) in active.items():
        if pid in affected:m.cell(i,11,"=COUNTIF('"+FACTS+"'!$A$5:$A$"+str(factlast)+",A"+str(i)+")")
    queue=[x for _,x in rows(q)]
    stats=dict(base_stats)
    stats.update(facts=len(rows(f)),relationships=len(rows(r)),parts=len(active),new_relationships=base_stats['new_relationships']+rel_added,parts_with_conflicting_facts=sum(bool(v) for v in conf.values()),queue_states=dict(Counter(x['state'] for x in queue)),harting_catalogue_version=VERSION,registry_nodes=len(queue),added_parts=len(active)-base_stats['seed_parts'],harting_parts_before=old_count,harting_parts_after=len(index),harting_added_parts=len(new_ids),harting_facts_before=old_facts,harting_facts_after=sum(x.get('manufacturer')==MAKER for _,x in rows(f)),harting_relations_before=old_rels,harting_relations_after=sum(x.get('manufacturer_a')==MAKER and x.get('manufacturer_b')==MAKER for _,x in rows(r)),harting_added_relationships=rel_added,harting_archived_product_pages=len(archived))
    for w in (meta,b['33_Closure_Summary']):
        old={x['key']:i for i,x in rows(w)}
        vals={**stats,'current_parts':stats['parts'],'current_registry_nodes':stats['registry_nodes'],'current_facts':stats['facts'],'current_relationships':stats['relationships'],'label_reconciliation_version':VERSION}
        for k,v in vals.items():
            if isinstance(v,dict):v=json.dumps(v,ensure_ascii=False)
            if k in old:put(w,old[k],dict(value=v))
            else:append_row(w,dict(key=k,value=v))
    frontier=json.loads(path.with_suffix('.frontier.json').read_text(encoding='utf-8'))
    frontier['parts']=queue
    tmp=path.with_name('harting-patched.xlsx');b.save(tmp);b.close()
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
        ap.write_text(code.replace('REPAIR_DB_SHA256 = frozenset({','REPAIR_DB_SHA256 = frozenset({\n    # Exact unedited previous distribution; preserve a backup on upgrade.\n    "'+oldhash+'",',1),encoding='utf-8')
    print(json.dumps(stats,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
