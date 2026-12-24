"""Source-backed interface checks, not electrical or production approval."""
import json
import re
from catalog_rules_v3 import _identity
FIELDS={'CONTACT_FIT':('contact_gender',),'CONTACT_ELIGIBILITY':('contact_gender',),'MATING_INTERFACE':('positions','contact_gender'),'MATING_DECLARED':('shell_size','positions','contact_gender'),'FRAME_HOOD':('shell_size',),'BACKSHELL_FIT':('shell_size','rear_thread'),'MODULE_FRAME':('contact_gender',),'TOOL_SELECTION':(),'DUMMY_FRAME':(),'GLAND_HOOD':(),'HARTING_MODULE_FRAME':(),'INSERT_ENCLOSURE':('shell_size',)}
LIMIT='이 판정은 지정 기구 접속부/적용 접점만 확인합니다. 실제 캐비티 배치, 전선·압착, 전압·전류·온도, 핀맵, 사내 승인은 별도입니다.'

def evaluate_pair(cat,a,b,context=None):
    context=context or {}
    records=[r for r in cat.pairs.get(frozenset((a.pn,b.pn)),()) if r.get('rule_schema')=='MECHANICAL_V4' and r.get('decision_scope') in FIELDS and r.get('evidence_status') in {'CATALOG_VERIFIED','MANUFACTURER_DECLARED'} and r.get('source_url') and r.get('source_location')]
    if not records:return None
    def why(r):return '[%s] %s: %s / %s / %s'%(r['relation_id'],r['decision_scope'],r.get('conditions',''),r['source_location'],r['source_url'])
    rejects=[r for r in records if r.get('mechanical_decision')=='NG']
    if rejects:return 'ng',[why(r) for r in rejects]
    accepted=[r for r in records if r.get('mechanical_decision')=='OK' and r.get('automatic_ok')==1]
    if not accepted:return 'unknown',[why(r) for r in records]+['공구/공정 선택은 추가 확인 필요']
    missing=[]
    for r in accepted:
        scope=r['decision_scope']
        for field in FIELDS[scope]:
            x,xc=_identity(cat,a,field);y,yc=_identity(cat,b,field)
            if xc or yc:missing.append('상충 사양: '+field);continue
            if x is None or y is None:missing.append('필수 사양 없음: '+field);continue
            bad=x==y if scope in ('MATING_INTERFACE','MATING_DECLARED') and field=='contact_gender' else x!=y
            if bad:return 'ng',['접속부 사양 불일치: %s=%s / %s'%(field,x,y),why(r)]
        if scope=='HARTING_MODULE_FRAME':
            if {a.get('category'),b.get('category')}!={'INSERT','FRAME'}:
                return 'unknown',['모듈/프레임 분류 확인 필요',why(r)]
            module,frame=(a,b) if a.get('category')=='INSERT' else (b,a)
            slots,sc=_identity(cat,module,'module_slots')
            cap,cc=_identity(cat,frame,'module_capacity')
            sex,xc=_identity(cat,module,'contact_gender')
            side,yc=_identity(cat,frame,'frame_side')
            if sc or cc or xc or yc or None in (slots,cap,sex,side):
                missing.append('모듈 슬롯/프레임 방향 사양 미확인')
            elif not isinstance(slots,(int,float)) or not isinstance(cap,(int,float)) or slots<=0 or cap<=0:
                missing.append('슬롯 수 사양 오류')
            elif slots>cap or sex!=side:return 'ng',['프레임 슬롯 또는 방향 불일치',why(r)]
        if scope=='INSERT_ENCLOSURE' and not ({a.get('category'),b.get('category')} in ({'INSERT','HOOD'},{'INSERT','HOUSING'})):
            return 'unknown',['인서트/후드/하우징 분류 확인 필요',why(r)]
        if scope=='DUMMY_FRAME':
            if {a.get('category'),b.get('category')}!={'INSERT','FRAME'}:
                return 'unknown',['더미 모듈/프레임 분류 확인 필요',why(r)]
            module,frame=(a,b) if a.get('category')=='INSERT' else (b,a)
            role,rc=_identity(cat,module,'module_role')
            slots,sc=_identity(cat,module,'module_slots')
            cap,cc=_identity(cat,frame,'module_capacity')
            if rc or sc or cc or role!='DUMMY' or slots is None or cap is None:
                missing.append('더미 모듈/프레임 슬롯 사양 미확인')
            elif not isinstance(slots,(int,float)) or not isinstance(cap,(int,float)) or slots<=0 or cap<=0:
                missing.append('슬롯 수 사양 오류')
            elif slots>cap:return 'ng',['프레임 슬롯 수 부족',why(r)]
        if scope=='GLAND_HOOD':
            if {a.get('category'),b.get('category')}!={'GLAND','HOOD'}:
                return 'unknown',['글랜드/후드 분류 확인 필요',why(r)]
            dimensions=[]
            for p in (a,b):
                nom=set();pitches=set();invalid=False
                for field in ('thread','thread_nominal'):
                    for fact in cat.facts.get((p.pn,field),()):
                        if fact.get('evidence_scope') not in {'EXACT_PRODUCT','CATALOG_TABLE'} or not fact.get('source_url'):continue
                        val=str(fact.get('value') or '').strip().upper()
                        if not val:continue
                        m=re.fullmatch(r'(M|PG)\s*(\d+(?:\.\d+)?)(?:\s*[X×*]\s*(\d+(?:\.\d+)?))?',val)
                        if not m:invalid=True;continue
                        nom.add((m[1],float(m[2])))
                        if m[3]:pitches.add(float(m[3]))
                if invalid or len(nom)!=1 or len(pitches)>1:
                    missing.append('나사 사양 누락/충돌: '+p.part_number)
                dimensions.append((next(iter(nom),None) if len(nom)==1 else None,next(iter(pitches),None) if len(pitches)==1 else None))
            (x,xp),(y,yp)=dimensions
            if x and y and x!=y:return 'ng',['글랜드/후드 나사 호칭 불일치',why(r)]
            if xp is not None and yp is not None and xp!=yp:return 'ng',['글랜드/후드 나사 피치 불일치',why(r)]
            # Exact manufacturer compatible-parts listing supports this interface.
            # Do not infer an unprinted hood thread pitch from the gland alone.
        if scope=='BACKSHELL_FIT':
            x,xc=_identity(cat,a,'rear_thread_gender');y,yc=_identity(cat,b,'rear_thread_gender')
            if xc or yc or x is None or y is None:missing.append('후면 나사 암수 미확인')
            elif {x,y}!={'INTERNAL','EXTERNAL'}:return 'ng',['후면 나사 암수 불일치',why(r)]
        if scope in ('MATING_INTERFACE','MATING_DECLARED'):
            for field in ('keying','pitch_mm'):
                x,xc=_identity(cat,a,field);y,yc=_identity(cat,b,field)
                if xc or yc:missing.append('상충 사양: '+field)
                elif x is not None and y is not None and x!=y:return 'ng',['키/피치 불일치: '+field,why(r)]
        try:
            required=json.loads(r.get('required_context_json') or '{}')
            if not isinstance(required,dict):raise ValueError('expected object')
        except (ValueError,TypeError):return 'unknown',['적용조건 형식 오류',why(r)]
        for k,v in required.items():
            if k not in context:missing.append('도면/실물 확인값 필요: '+k)
            elif type(v) is not type(context[k]) or v!=context[k]:return 'ng',['적용조건 불일치: '+k,why(r)]
    if missing:return 'unknown',list(dict.fromkeys(missing))+[why(r) for r in accepted]
    return 'ok',[why(r) for r in accepted]+[LIMIT]
