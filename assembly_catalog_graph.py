"""Catalogue edges within an existing drawing group. No transitive fit inference."""
from itertools import combinations

def select_pairs(catalog,refs,groups,geometric_pairs):
    selected={tuple(sorted(p)) for p in geometric_pairs}
    if catalog is None:return sorted(selected)
    explicit=set()
    for group in groups:
        for i,j in combinations(group,2):
            a,b=refs[i].db,refs[j].db
            if a is None or b is None:continue
            if any(r.get('rule_schema') in {'MECHANICAL_V3','MECHANICAL_V4'} and r.get('source_url') and r.get('source_location') and r.get('decision_scope')!='TOOL_SELECTION' for r in catalog.pairs.get(frozenset((a.pn,b.pn)),())):explicit.add(tuple(sorted((i,j))))
    selected.update(explicit);neighbors={}
    for i,j in explicit:neighbors.setdefault(i,set()).add(j);neighbors.setdefault(j,set()).add(i)
    # Contact and backshell both mount to the connector, not to each other.
    # Remove only that incidental adjacency when both exact connector edges exist.
    for i,j in list(selected-explicit):
        a,b=refs[i].db,refs[j].db
        if a is None or b is None or {a.row.get('category'),b.row.get('category')}!={'CONTACT','BACKSHELL'}:continue
        for k in neighbors.get(i,set()) & neighbors.get(j,set()):
            if refs[k].db.row.get('category') in {'CONNECTOR','INSERT'}:selected.discard((i,j));break
    for group in groups:
        topology=hmn_topology(catalog,refs,group)
        if topology:
            edges,_,_=topology
            inside=set(group)
            selected={pair for pair in selected if not (pair[0] in inside and pair[1] in inside) or pair in edges}
            selected.update(edges)
    return sorted(selected)


def hmn_topology(catalog,refs,group):
    """Only recognize a single-frame assembly with all direct, verified edges.
    An incidental geometric neighbor is never an independent fit approval.
    Keep unresolved/ambiguous groups on the original pair-selection path.
    """
    if catalog is None or not hasattr(catalog,'fact') or not hasattr(catalog,'check_pair'):
        return None
    if any(refs[i].db is None for i in group):return None
    p={i:refs[i].db for i in group}
    makers={str(x.manufacturer).replace(' ','').upper() for x in p.values()}
    if makers not in ({'TECONNECTIVITY'},{'HARTING'}):return None
    harting=makers=={'HARTING'}
    kinds={i:x.get('category') for i,x in p.items()}
    if not set(kinds.values())<={'FRAME','HOOD','INSERT','CONTACT','GLAND'}:return None
    frames=[i for i in group if kinds[i]=='FRAME']
    hoods=[i for i in group if kinds[i]=='HOOD']
    modules=[i for i in group if kinds[i]=='INSERT']
    if len(frames)!=1 or len(hoods)>1 or not modules:return None
    f=frames[0]
    if p[f].get('family') not in ({'Han-Modular hinged frame','Han-Modular hinged frame plus'} if harting else {'HMN HD frame','HMN regular frame'}):return None
    cap=catalog.fact(p[f],'module_capacity')
    if not isinstance(cap,(int,float)) or cap<=0 or int(cap)!=cap:return None
    def verified(i,j,scopes):
        rows=catalog.pairs.get(frozenset((p[i].pn,p[j].pn)),())
        return any(r.get('decision_scope') in scopes and r.get('rule_schema') in {'MECHANICAL_V3','MECHANICAL_V4'} and r.get('automatic_ok')==1 and r.get('mechanical_decision')=='OK' and r.get('source_url') and r.get('source_location') for r in rows) and catalog.check_pair(p[i],p[j])[0]=='ok'
    edges=set()
    def add(i,j):edges.add(tuple(sorted((i,j))))
    if hoods:
        if not verified(f,hoods[0],{'FRAME_HOOD'}):return None
        add(f,hoods[0])
    for i in modules:
        if not verified(i,f,{'HARTING_MODULE_FRAME','DUMMY_FRAME'} if harting else {'MODULE_FRAME','DUMMY_FRAME'}):return None
        add(i,f)
    for i in group:
        if kinds[i]=='CONTACT':
            parents=[j for j in modules if verified(i,j,{'CONTACT_FIT','CONTACT_ELIGIBILITY'})]
            if len(parents)!=1:return None
            add(i,parents[0])
        if kinds[i]=='GLAND':
            if len(hoods)!=1 or not verified(i,hoods[0],{'GLAND_HOOD'}):return None
            add(i,hoods[0])
    # An explicit extra interface or prohibition must not be suppressed.
    for i,j in combinations(group,2):
        if tuple(sorted((i,j))) in edges:continue
        if any(r.get('rule_schema') in {'MECHANICAL_V3','MECHANICAL_V4'} and r.get('source_url') and r.get('source_location') and r.get('decision_scope')!='TOOL_SELECTION' for r in catalog.pairs.get(frozenset((p[i].pn,p[j].pn)),())):return None
    slots=[]
    for i in modules:
        n=catalog.fact(p[i],'module_slots')
        if not isinstance(n,(int,float)) or n<=0 or int(n)!=n:return None
        slots.append(int(n))
    # Box labels are not quantities. Report the represented minimum, not an
    # assertion about the actual number of assemblies or filled slots.
    minimum=sum(slots)
    dummy=sum(catalog.fact(p[i],'module_role')=='DUMMY' for i in modules)
    note=f'프레임 {int(cap)}슬롯 / 표시 모듈 {minimum}슬롯(더미 {dummy}개 포함). 실제 BOM 수량·장착 순서·빈 슬롯·상대 프레임 배치는 별도 확인.'
    state='unknown' if minimum>cap else 'ok'
    if minimum>cap:note='표시 모듈이 단일 프레임 용량을 초과 — '+note
    return edges,state,note
