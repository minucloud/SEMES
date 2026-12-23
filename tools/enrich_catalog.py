"""Idempotent source-backed catalogue extension; preserve original IDs and observations.
Plain sheets only: no Excel Table, drawing, chart or comment objects are created.
"""
from __future__ import annotations
import argparse
from collections import Counter, defaultdict
from copy import copy
import hashlib
import json
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from catalog_v3_data import catalog, VERSION
from catalog_rules_v3 import normalized_fact

MASTER='02_품목마스터'; RAW='03_원본236행'; FACTS='08_사양근거'; REL='09_호환관계'; SOURCES='15_제조사출처'
COVER='24_호환보강감사'; ALIAS='25_공식품번별칭'; CONFLICT='26_사양충돌'; META='27_버전정보'


def headers(ws):
    return [str(c.value or '').split('\n')[-1].strip() for c in ws[4]]


def rows(ws):
    hs=headers(ws)
    return [(i,dict(zip(hs,values))) for i,values in enumerate(ws.iter_rows(min_row=5,values_only=True),5) if any(v not in (None,'') for v in values)]


def norm(maker,pn):
    m=str(maker).upper().replace(' ','').replace('.','')
    m={'TE':'TECONNECTIVITY','AMP':'TECONNECTIVITY','PHOENIX':'PHOENIXCONTACT','PHEONIX':'PHOENIXCONTACT'}.get(m,m)
    p=re.sub(r'\s+','',str(pn)).upper()
    if m in ('MOLEX','HARTING') and re.fullmatch(r'[0-9-]+',p):
        p=p.replace('-','')
        if m=='MOLEX':p=p.zfill(10)
    return m,p


def append(ws,record):
    hs=headers(ws)
    index=5 if ws.max_row==5 and not any(c.value is not None for c in ws[5]) else ws.max_row+1
    for j,h in enumerate(hs,1):
        cell=ws.cell(index,j,record.get(h))
        if index!=5 and ws.cell(5,j).has_style:cell._style=copy(ws.cell(5,j)._style)
        cell.alignment=Alignment(vertical='top',wrap_text=True)
        if isinstance(cell.value,str):
            cell.data_type='s';cell.number_format='@'
            if cell.value.startswith('https://'):
                cell.hyperlink=cell.value
                cell.font=Font(name='Calibri',size=11,color='008040',underline='single')
    ws.row_dimensions[index].height=60
    ws.auto_filter.ref=f'A4:{get_column_letter(len(hs))}{index}'
    return index


def extend_headers(ws,extra):
    hs=headers(ws)
    for h in extra:
        if h not in hs:
            j=len(hs)+1;ws.cell(4,j,h);ws.cell(4,j)._style=copy(ws.cell(4,1)._style)
            ws.column_dimensions[get_column_letter(j)].width=30;hs.append(h)
    ws.auto_filter.ref=f'A4:{get_column_letter(len(hs))}{ws.max_row}'


def new_sheet(wb,name,hs,title,note):
    ws=wb.create_sheet(name)
    for row,value,size in [(1,title,18),(2,note,11)]:
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=min(8,len(hs)))
        c=ws.cell(row,1,value);c.font=Font(name='Calibri',size=size,bold=row==1,color='FFFFFF' if row==1 else 'B86E00')
        if row==1:c.fill=PatternFill('solid',fgColor='17365D')
        c.alignment=Alignment(wrap_text=True,vertical='center');ws.row_dimensions[row].height=32 if row==1 else 45
    for j,h in enumerate(hs,1):
        c=ws.cell(4,j,h);c.font=Font(name='Calibri',size=11,bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='17365D');c.alignment=Alignment(wrap_text=True,vertical='center')
        ws.column_dimensions[get_column_letter(j)].width=25 if j<6 else 40
        ws.cell(5,j).font=Font(name='Calibri',size=11,color='008040')
    ws.row_dimensions[4].height=34
    ws.freeze_panes='C5';ws.sheet_view.showGridLines=False
    return ws


def cache_formulas(path):
    """Evaluate the workbook's known COUNTIF/COUNTIFS/MAX/SUM summary formula shapes.
    Preserve formula XML and write numeric caches without round-tripping through Office.
    Unknown formulas fail instead of receiving fabricated cached values.
    """
    wb=load_workbook(path,data_only=False)
    master=[r for _,r in rows(wb[MASTER])];raw=[r for _,r in rows(wb[RAW])];facts=[r for _,r in rows(wb[FACTS])]
    fact_count=Counter(r['part_id'] for r in facts);memo={};cache={}
    def value(sheet,coord):
        key=(sheet,coord)
        if key in memo:return memo[key]
        c=wb[sheet][coord];v=c.value
        if c.data_type!='f':return v
        f=v[1:]
        if sheet==MASTER and f.startswith('COUNTIF('):n=fact_count[wb[sheet][f'A{c.row}'].value]
        elif sheet==MASTER and f.startswith(('MAX(','SUM(')):
            refs=re.findall(r"'([^']+)'!([A-Z]+\d+)",f)
            vs=[value(sh,cell) for sh,cell in refs];vs=[v for v in vs if isinstance(v,(int,float))]
            n=max(vs,default=0) if f.startswith('MAX(') else sum(vs)
        elif sheet.startswith('01_'):
            m=wb[sheet][f'A{c.row}'].value
            rm=[r for r in raw if r.get('manufacturer_normalized')==m]
            observed=[r for r in master if r.get('manufacturer')==m and r.get('origin')=='OBSERVED']
            total=sum(float(r.get('pdf_count') or 0) for r in raw)
            counts={2:len(rm),3:len(rm)/len(raw) if raw else 0,4:sum(float(r.get('pdf_count') or 0) for r in rm),5:sum(float(r.get('pdf_count') or 0) for r in rm)/total if total else 0,6:len(observed),7:sum(fact_count[r['part_id']]>0 for r in observed),8:sum(fact_count[r['part_id']]>0 for r in observed)/len(observed) if observed else 0}
            if c.column not in counts:raise ValueError(f'Unknown formula {sheet}!{coord}: {v}')
            n=counts[c.column]
        else:raise ValueError(f'Unknown formula {sheet}!{coord}: {v}')
        memo[key]=n;return n
    for ws in wb:
        for row in ws:
            for c in row:
                if c.data_type=='f':cache[ws.title,c.coordinate]=value(ws.title,c.coordinate)
    wb.close()
    with ZipFile(path) as z:contents={i.filename:z.read(i.filename) for i in z.infolist()}
    ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    book=ET.fromstring(contents['xl/workbook.xml'])
    names=[s.attrib['name'] for s in book.findall('s:sheets/s:sheet',ns)]
    for i,name in enumerate(names,1):
        filename=f'xl/worksheets/sheet{i}.xml';blob=contents[filename].decode('utf-8')
        for (sh,coord),v in cache.items():
            if sh!=name:continue
            pattern=rf'(<c\b[^>]*\br="{coord}"[^>]*>)(.*?)(</c>)'
            def sub(m):
                body=re.sub(r'<v(?:\s[^>]*)?>.*?</v>|<v\s*/>','',m.group(2),flags=re.S)
                return m.group(1)+body+f'<v>{v}</v>'+m.group(3)
            blob,count=re.subn(pattern,sub,blob,count=1,flags=re.S)
            if count!=1:raise ValueError(f'Formula cell not found: {sh}!{coord}')
        contents[filename]=blob.encode('utf-8')
    temp=Path(str(path)+'.cachetmp')
    with ZipFile(temp,'w',ZIP_DEFLATED) as z:
        for n,b in contents.items():z.writestr(n,b)
    temp.replace(path)
    return len(cache)


def enrich(source,output):
    source,output=Path(source),Path(output)
    wb=load_workbook(source)
    if META in wb.sheetnames:
        version={r['key']:r['value'] for _,r in rows(wb[META])}
        wb.close()
        if version.get('catalog_version')!=VERSION:raise ValueError('Reconcile existing catalogue version before upgrading.')
        if source!=output:output.write_bytes(source.read_bytes())
        return version
    for ws in wb:
        if ws.tables or ws._charts or ws._images:raise ValueError('Input must be a clean plain-sheet workbook.')
    original=rows(wb[MASTER]);byid={r['part_id']:r for _,r in original};original_ids=set(byid)
    index={norm(r['manufacturer'],r['part_number']):r['part_id'] for r in byid.values()}
    master=wb[MASTER];facts=wb[FACTS];relations=wb[REL];sources=wb[SOURCES]
    manifest=catalog();added=newfacts=newrelations=0
    aliases=new_sheet(wb,ALIAS,['part_id','manufacturer','alias','canonical_part_number','identity_status','source_id','source_url','source_location'],'공식 품번·별칭 대조','제조사 문서에서 확인된 동일품만 연결합니다. 비슷한 문자열·오탈자는 자동으로 동일품 처리하지 않습니다.')
    for sid,(maker,title,url,location,revision) in manifest['sources'].items():
        append(sources,dict(source_id=sid,manufacturer=maker,title=title,url=url,scope='MANUFACTURER_CATALOGUE',location=location,revision=revision,checked_on='2026-12-23',verification_note='Manufacturer-authored table; distributor mirrors explicitly identified. Mechanical scope only.'))
    for p in manifest['parts']:
        k=norm(p['manufacturer'],p['part_number']);pid=index.get(k)
        if not pid:
            options={index[norm(p['manufacturer'],a)] for a in p['aliases'] if norm(p['manufacturer'],a) in index}
            if len(options)>1:raise ValueError('Conflicting catalogue identity: '+p['part_number'])
            pid=next(iter(options)) if options else None
        if not pid:
            pid='V3-'+hashlib.sha256('|'.join(k).encode()).hexdigest()[:10].upper()
            record=dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],category=p['category'],family=p['family'],origin='CATALOG_CANDIDATE',evidence_status='CATALOG_VERIFIED',pdf_count_lower=0,pdf_count_upper=0,usage_note='카탈로그 확장 후보: 제공 도면에서 실제 사용이 확인된 품목이 아님.',spec_field_count=0,risk_priority='REVIEW',catalog_url=manifest['sources'][p['source']][2],catalog_link_scope='MANUFACTURER_TABLE',engineering_approval='NOT_REVIEWED',remarks='기구 접속부 관계만 검증. 전기·공정·사내 승인 별도.',application_catalog_url=manifest['sources'][p['source']][2])
            append(master,record);byid[pid]=record;added+=1
        index[k]=pid
        for alias in [p['part_number'],*p['aliases']]:
            ak=norm(p['manufacturer'],alias)
            if ak in index and index[ak]!=pid:raise ValueError('Alias collision: '+alias)
            index[ak]=pid
            if norm(p['manufacturer'],byid[pid]['part_number'])!=ak:
                append(aliases,dict(part_id=pid,manufacturer=p['manufacturer'],alias=alias,canonical_part_number=byid[pid]['part_number'],identity_status='CATALOG_ALIAS_CONFIRMED',source_id=p['source'],source_url=manifest['sources'][p['source']][2],source_location=p['location']))
        for field,v in p['facts'].items():
            unit={'pitch_mm':'mm','insulation_min_mm':'mm','insulation_max_mm':'mm','wire_min_mm2':'mm2','wire_max_mm2':'mm2','plating_thickness_um':'um'}.get(field,'')
            append(facts,dict(part_id=pid,manufacturer=byid[pid]['manufacturer'],part_number=byid[pid]['part_number'],field=field,value=v,value_number=v if isinstance(v,(int,float)) else None,value_text=str(v),unit=unit,evidence_scope='CATALOG_TABLE',condition='Manufacturer table; '+p['location'],source_id=p['source'],source_url=manifest['sources'][p['source']][2],engineering_approval='NOT_REVIEWED'))
            newfacts+=1
    extend_headers(relations,['rule_schema','decision_scope','mechanical_decision','source_location','required_context_json','basis_type'])
    positive=Counter();negative=Counter();seen=set()
    for rule in manifest['rules']:
        for pa in rule['left']:
            for pb in rule['right']:
                ka,kb=norm(rule['manufacturer'],pa),norm(rule['manufacturer'],pb)
                if ka not in index or kb not in index:raise ValueError('Rule endpoint missing: '+pa+' / '+pb)
                a,b=index[ka],index[kb]
                conditions=json.dumps(rule['required'],sort_keys=True)
                signature=(frozenset((a,b)),rule['scope'],rule['decision'],conditions)
                if signature in seen:continue
                seen.add(signature)
                rid='V3_'+rule['id']+'_'+hashlib.sha256((a+'|'+b).encode()).hexdigest()[:8].upper()
                decision=rule['decision'];sid=rule['source']
                relation='REJECTS_CONTACT' if decision=='NG' and rule['scope']=='CONTACT_FIT' else {'CONTACT_FIT':'USES_CONTACT','MATING_INTERFACE':'MATES_WITH','HOOD_INSERT':'MOUNTS_INSERT','MODULE_FRAME':'MOUNTS_MODULE'}[rule['scope']]
                append(relations,dict(relation_id=rid,manufacturer_a=byid[a]['manufacturer'],entity_a=byid[a]['part_number'],relation_type=relation,manufacturer_b=byid[b]['manufacturer'],entity_b=byid[b]['part_number'],scope='EXACT_PN_CATALOG_TABLE',evidence_status='CATALOG_VERIFIED',catalog_decision=decision,conditions=rule['conditions'],source_id=sid,engineering_approval='NOT_REVIEWED',automatic_ok=1 if decision=='OK' else 0,part_id_a=a,part_id_b=b,source_url=manifest['sources'][sid][2],rule_schema='MECHANICAL_V3',decision_scope=rule['scope'],mechanical_decision=decision,source_location=rule['location'],required_context_json=conditions,basis_type='EQUIPMENT_OEM_KIT' if sid=='V3_XP_CH' else 'MANUFACTURER_TABLE'))
                counter=positive if decision=='OK' else negative
                counter[a]+=1;counter[b]+=1;newrelations+=1
    audit=new_sheet(wb,COVER,['part_id','manufacturer','part_number','origin','mechanical_ok_relations','mechanical_ng_relations','coverage_status','remaining_work','source_url'],'전체 품목 호환관계 보강 감사','원본 230품목 모두 점검. 미확인 품목도 삭제하지 않습니다. 카탈로그 후보는 실제 사용률에 포함하지 않습니다.')
    for pid,p in byid.items():
        status='SCOPED_RELATION_AVAILABLE' if positive[pid] else 'EXCLUSION_ONLY' if negative[pid] else 'NO_VERIFIED_RELATION'
        missing='기구 접속부만 확인. 실제 전선·압착·도금·핀맵·전류·전압·온도·공정 승인 별도.' if positive[pid] else '정확한 상대 품번/적용표/조립 도면 추가 확인 필요. 같은 시리즈·크기만으로 호환 추정 금지.'
        if p['category'] in ('TERMINAL_LUG','FERRULE','GLAND','GLAND_ADAPTER','CABLE','RF_CABLE'):
            missing='스터드/나사/전선/피복·케이블 외경/기기 포트의 실제 규격 필요. 커넥터-접점 조합표와 구분.'
        append(audit,dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],origin=p['origin'],mechanical_ok_relations=positive[pid],mechanical_ng_relations=negative[pid],coverage_status=status,remaining_work=missing,source_url=p.get('catalog_url')))
    conflict=new_sheet(wb,CONFLICT,['part_id','manufacturer','part_number','field','values','source_ids','source_urls','action'],'상충 사양 검토 목록','숫자 표시·동일 AWG 집합·단순 표기 차이는 정규화합니다. 실질적으로 다른 값은 임의 선택하지 않습니다.')
    grouped=defaultdict(list)
    for _,row in rows(facts):
        if row.get('evidence_scope') in ('EXACT_PRODUCT','CATALOG_TABLE') and row.get('source_url'):grouped[row['part_id'],row['field']].append(row)
    conflicts=0
    for (pid,field),rs in grouped.items():
        values={normalized_fact(r['value'],field) for r in rs}
        if len(values)>1:
            conflicts+=1;p=byid[pid]
            append(conflict,dict(part_id=pid,manufacturer=p['manufacturer'],part_number=p['part_number'],field=field,values=' | '.join(sorted({str(r['value']) for r in rs})),source_ids=' | '.join(sorted({str(r['source_id']) for r in rs})),source_urls=' | '.join(sorted({str(r['source_url']) for r in rs})),action='REVIEW; 원문 조건/품번별 도면 대조. 자동 선택 금지.'))
    stats=dict(catalog_version=VERSION,original_parts=len(original_ids),parts=len(byid),added_candidates=added,new_facts=newfacts,facts=facts.max_row-4,new_relationships=newrelations,relationships=relations.max_row-4,original_parts_with_positive_relationships=sum(positive[p]>0 for p in original_ids),original_parts_with_negative_only=sum(negative[p]>0 and not positive[p] for p in original_ids),original_parts_no_relation=sum(not positive[p] and not negative[p] for p in original_ids),spec_conflicts=conflicts,approval_scope='MECHANICAL_INTERFACE_ONLY',electrical_approval='NOT_ASSESSED',company_approval='NOT_CHANGED')
    meta=new_sheet(wb,META,['key','value'],'카탈로그 버전 및 검증 범위','품목 수·관계 수는 실제 생성 결과입니다. 기구적 호환과 최종 설계 승인은 다릅니다.')
    meta.column_dimensions['A'].width=55;meta.column_dimensions['B'].width=85
    for k,v in stats.items():append(meta,dict(key=k,value=v))
    for ws in wb:
        for row in ws:
            for c in row:
                if c.data_type=='f':
                    f=c.value
                    for col in ('B','F','K'):
                        f=f.replace(f"'{MASTER}'!${col}$5:${col}$234",f"'{MASTER}'!${col}$5:${col}${master.max_row}")
                    f=re.sub(r"('"+re.escape(FACTS)+r"'!\$A\$5:\$A\$)\d+",lambda m:m.group(1)+str(facts.max_row),f)
                    c.value=f
    for i,p in rows(master):master.cell(i,11,f'=COUNTIF(\'{FACTS}\'!$A$5:$A${facts.max_row},A{i})')
    for name in (COVER,ALIAS,CONFLICT,META):
        ws=wb[name];ws.auto_filter.ref=f'A4:{get_column_letter(ws.max_column)}{ws.max_row}'
    output.parent.mkdir(parents=True,exist_ok=True)
    wb.save(output);wb.close();stats['formula_count']=cache_formulas(output)
    with ZipFile(output) as z:
        assert z.testzip() is None
        for name in z.namelist():
            assert not name.startswith(('xl/tables/','xl/drawings/','xl/charts/','xl/comments/'))
            if name.endswith(('.xml','.rels')):ET.fromstring(z.read(name))
    check=load_workbook(output,data_only=True)
    assert {r['part_id'] for _,r in rows(check[MASTER])}==set(byid)
    assert sum(r['origin']=='OBSERVED' for _,r in rows(check[MASTER]))==sum(r['origin']=='OBSERVED' for _,r in original)
    for ws in check:
        for row in ws:
            for c in row:assert c.data_type!='e',(ws.title,c.coordinate,c.value)
    check.close()
    output.with_suffix('.audit.json').write_text(json.dumps(stats,indent=2,ensure_ascii=False),encoding='utf-8')
    print(json.dumps(stats,indent=2,ensure_ascii=False))
    return stats


if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('--input',default='data/harness_parts_db.xlsx');parser.add_argument('--output',default='data/harness_parts_db.xlsx');args=parser.parse_args()
    enrich(args.input,args.output)
