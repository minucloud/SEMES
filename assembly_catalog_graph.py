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
    return sorted(selected)
