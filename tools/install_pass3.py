"""Install archived retrieval pass and normalize explicit manufacturer labels."""
from collections import Counter, defaultdict
from pathlib import Path
from shutil import copy2
from zipfile import ZipFile
import sys,json,re
from openpyxl import load_workbook
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from tools.build_closed_loop import append_row, REQUIRED
from tools.enrich_catalog import rows,headers,extend_headers,cache_formulas,MASTER,FACTS,REL,META
from catalog_rules_v3 import normalized_fact

def fields(maker,category,label,value):
    v=str(value).strip();out={}
    if maker=='AMPHENOL':
        if label=='Number of Contacts' and category=='CONNECTOR' and v.isdigit() and int(v)>0:out['positions']=int(v)
        if label in {'Contact Pin or Socket','Contact Pin/Socket','Contact Type (Pin/Socket)'} and v.upper() in {'PIN','SOCKET'}:out['contact_gender']=v.upper()
        if label=='Contact Size' and re.fullmatch(r'\d{1,2}',v):out['contact_size']=v
        if label=='Voltage' and category=='CONNECTOR' and re.fullmatch(r'\d+(?:\.\d+)?',v):out['catalog_voltage_V']=float(v)
        notes={'Amperage':'catalog_current_conditions','Salt Spray':'salt_spray_conditions','Mating Parts':'manufacturer_mating_note','Insulation Diameter (OD) Min-Max':'insulation_diameter_note'}
        if label in notes:out[notes[label]]=v
        if label=='AWG':
            m=re.fullmatch(r'(\d{1,2})\s*-\s*(\d{1,2})(?:\s*AWG)?',v,re.I)
            if category=='CONTACT' and m:out['wire_awg_set']='..'.join(map(str,sorted(map(int,m.groups()))))
            elif category!='CONTACT':out['catalog_awg_conditions']=v
        if label=='Wire Range mm2' and category=='CONTACT':
            m=re.fullmatch(r'(\d*\.?\d+)\s*-\s*(\d*\.?\d+)\s*mm[2²]',v,re.I)
            if m:out['wire_min_mm2'],out['wire_max_mm2']=sorted(map(float,m.groups()))
        if label=='Contact Type' and v.upper()=='CRIMP' and category=='CONTACT':out['termination']='CRIMP'
    if maker=='HARTING' and category=='CONTACT' and label=='Conductor cross-section (AWG)':
        m=re.fullmatch(r'AWG\s+(\d{1,2})(?:\s*\.{3}\s*AWG\s+(\d{1,2}))?',v,re.I)
        if m:
            a,b=int(m[1]),int(m[2] or m[1]);out['wire_awg_set']=str(a) if a==b else '%d..%d'%tuple(sorted((a,b)))
    return out

def main():
    data=Path('data');src=Path('pass3')
    old=json.loads((data/'harness_parts_db.frontier.json').read_text(encoding='utf-8'));assert len(old['pending_urls'])==705
    (data/'catalog_url_frontier_v4.json').write_text(json.dumps({'pending_urls':old['pending_urls']},ensure_ascii=False,indent=2),encoding='utf-8')
    for suffix in ('xlsx','frontier.json','closed_loop.json'):
        name='harness_parts_db.'+suffix;copy2(src/'data'/name,data/name)
    for name in ('summary','results'):copy2(src/'research_scan'/('pass3_'+name+'.json'),data/('catalog_pass3_'+name+'.json'))
    path=data/'harness_parts_db.xlsx';b=load_workbook(path);m=b[MASTER];f=b[FACTS];r=b[REL];q=b['28_Research_Queue'];issues=b['32_Research_Issues'];raw=rows(b['31_Catalogue_Fields'])
    active={x['part_id']:(i,x) for i,x in rows(m)}
    hc={w.title:{h:j for j,h in enumerate(headers(w),1)} for w in b}
    def put(w,i,values):
        for k,v in values.items():
            j=hc[w.title].get(k)
            if j:
                c=w.cell(i,j);c.value=v
                if isinstance(v,str):c.data_type='s'
    ev=defaultdict(list);keys=set()
    for _,x in rows(f):
        if x.get('evidence_scope') in {'EXACT_PRODUCT','CATALOG_TABLE'} and x.get('source_url'):
            ev[x['part_id'],x['field']].append(x);keys.add((x['part_id'],x['field'],normalized_fact(x['value'],x['field']),x['source_url']))
    touched=set();changed=set();added=0
    def add(pid,k,v,x,note):
        nonlocal added
        url=x['source_url'];key=(pid,k,normalized_fact(v,k),url)
        if pid not in active or not url or key in keys:return
        keys.add(key);p=active[pid][1]
        record=dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],field=k,value=v,value_number=v if isinstance(v,(int,float)) else None,value_text=str(v),unit='mm2' if k.endswith('_mm2') else 'V' if k.endswith('_V') else '',evidence_scope='EXACT_PRODUCT',condition=note,source_id=x['source_id'],source_url=url,engineering_approval='NOT_REVIEWED')
        append_row(f,record);ev[pid,k].append(record);touched.add(pid);added+=1
    labels=defaultdict(dict)
    for _,x in raw:labels[x['part_id']][x['label']]=x
    for pid,(i,x) in active.items():
        if x['manufacturer']=='AMPHENOL' and x['category']=='UNCLASSIFIED' and {'Number of Contacts','Shell Size'}<=labels[pid].keys() and re.search(r'-(?:Plug|Receptacle)(?:-|$)',str(x.get('catalog_url') or ''),re.I):
            x['category']='CONNECTOR';put(m,i,{'category':'CONNECTOR'});changed.add(pid);touched.add(pid)
    for _,x in raw:
        pid=x['part_id']
        if pid in active:
            p=active[pid][1]
            for k,v in fields(p['manufacturer'],p['category'],x['label'],x['value']).items():add(pid,k,v,x,'Manufacturer labelled field: '+x['label'])
    for pid,(i,p) in active.items():
        if p['manufacturer']!='AMPHENOL':continue
        if p['part_number']=='RT0W71626PNH':
            x=labels[pid].get('Male or Female')
            if x and str(x['value']).upper()=='FEMALE':add(pid,'contact_gender','SOCKET',x,'Contradictory generic sex label; contact-specific field says Pin. Drawing review required.')
        if p['part_number']=='RT0W7106SNH':
            x=labels[pid].get('Voltage')
            if x and str(x['value'])=='250':add(pid,'catalog_voltage_V',150,x,'Indexed manufacturer title conflicts with 250 V specifications; review required.')
    per=defaultdict(dict);conf=defaultdict(set)
    for (pid,k),facts in ev.items():
        vs={normalized_fact(x['value'],k) for x in facts}
        if len(vs)!=1:conf[pid].add(k)
        else:
            kind,v=next(iter(vs));per[pid][k]=','.join(map(str,v)) if kind=='awg' else v
    qr={x['part_id']:i for i,x in rows(q)}
    oldissues={(x['part_id'],str(x.get('detail','')).split(':')[0]) for _,x in rows(issues) if x['kind']=='SPEC_CONFLICT'}
    for pid in touched:
        i,x=active[pid];missing=[k for k in REQUIRED.get(x['category'],['manufacturer_specification']) if k not in per[pid]]
        state='CONFLICT_REVIEW' if conf[pid] else 'SOURCE_REQUIRED' if not per[pid] else 'PARTIAL_SPECS' if missing else 'SPEC_FIELDS_PRESENT'
        values=dict(research_state_v4=state,mandatory_missing=', '.join(missing));x.update(values);put(m,i,values)
        put(q,qr[pid],dict(state=state,field_count=len(per[pid]),missing_fields=', '.join(missing),conflicts=', '.join(sorted(conf[pid]))))
        for k in conf[pid]:
            if (pid,k) not in oldissues:append_row(issues,dict(part_id=pid,kind='SPEC_CONFLICT',detail=k+': '+repr([y['value'] for y in ev[pid,k]]),source_url=' | '.join(sorted({y['source_url'] for y in ev[pid,k]}))))
    for categories,name in [({'CONNECTOR','INSERT'},'04_커넥터'),({'CONTACT','TERMINAL_LUG','FERRULE'},'05_핀접점'),({'HOOD','HOUSING','GLAND','FRAME','BACKSHELL','TOOL','GLAND_ADAPTER'},'06_기구글랜드')]:
        w=b[name];ids=[pid for pid in touched if active[pid][1]['category'] in categories]
        extend_headers(w,sorted({k for pid in ids for k in per[pid]}));hc[name]={h:j for j,h in enumerate(headers(w),1)}
        existing={x['part_id']:i for i,x in rows(w)}
        for pid in ids:
            val={**active[pid][1],**per[pid],**{k:None for k in conf[pid]}}
            if pid in existing:put(w,existing[pid],val)
            else:append_row(w,val)
    last=f.max_row
    for w in b:
        for row in w:
            for c in row:
                if c.data_type=='f':c.value=re.sub(r"('"+re.escape(FACTS)+r"'!\$A\$5:\$A\$)\d+",lambda g:g[1]+str(last),c.value)
    for i,_ in rows(m):m.cell(i,11,"=COUNTIF('"+FACTS+"'!$A$5:$A$"+str(last)+",A"+str(i)+")")
    queue=[x for _,x in rows(q)]
    stats=json.loads(path.with_suffix('.closed_loop.json').read_text(encoding='utf-8'))
    stats.update(facts=last-4,parts_with_conflicting_facts=sum(bool(v) for v in conf.values()),queue_states=dict(Counter(x['state'] for x in queue)),normalized_added_facts=added,corrected_categories=len(changed),affected_parts=len(touched))
    for w in (b[META],b['33_Closure_Summary']):
        existing={x['key']:i for i,x in rows(w)}
        for k,v in {**stats,'current_facts':stats['facts'],'label_reconciliation_version':'2026-12-24.pass3'}.items():
            v=json.dumps(v,ensure_ascii=False) if isinstance(v,dict) else v
            if k in existing:put(w,existing[k],{'value':v})
            else:append_row(w,dict(key=k,value=v))
    frontier=json.loads(path.with_suffix('.frontier.json').read_text(encoding='utf-8'));frontier['parts']=queue
    path.with_suffix('.frontier.json').write_text(json.dumps(frontier,ensure_ascii=False,indent=2),encoding='utf-8')
    tmp=path.with_name('pass3-normalized.xlsx');b.save(tmp);b.close();stats['formula_count']=cache_formulas(tmp)
    with ZipFile(tmp) as z:assert z.testzip() is None and not any(n.startswith(('xl/tables/','xl/drawings/','xl/charts/')) for n in z.namelist())
    tmp.replace(path);path.with_suffix('.closed_loop.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(stats,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
