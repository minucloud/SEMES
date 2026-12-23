"""Refresh visible master/detail sheets from exact, nonconflicting catalogue evidence.
Do not change observed usage, part IDs, company approval or source evidence.
Previous master labels are retained in separate columns. Plain Excel only.
"""
from collections import defaultdict
import json
from pathlib import Path
import sys
from openpyxl import load_workbook
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from catalog_v3_data import catalog
from catalog_rules_v3 import normalized_fact
from tools.enrich_catalog import MASTER, FACTS, REL, META, rows, headers, norm, extend_headers, append, cache_formulas

S = {2: MASTER, 8: FACTS, 9: REL}
VIEW_VERSION = '2026-12-23.catalog-views-1'


def sync(path):
    path = Path(path)
    book = load_workbook(path)
    version = {r.get('key'): r.get('value') for _, r in rows(book[META])}
    if version.get('view_version') == VIEW_VERSION:
        book.close()
        return {'idempotent': True, 'view_version': VIEW_VERSION}
    master = book[S[2]]
    extra = ['previous_family_v2', 'previous_evidence_status_v2', 'mechanical_coverage_status']
    extend_headers(master, extra)
    mh = {h:i+1 for i,h in enumerate(headers(master))}
    originals = {r['part_id']: (i, r) for i,r in rows(master)}
    bycode = {norm(r['manufacturer'],r['part_number']):pid for pid,(_,r) in originals.items()}
    factsets = defaultdict(list)
    for _, row in rows(book[S[8]]):
        if row.get('evidence_scope') in ('EXACT_PRODUCT','CATALOG_TABLE') and row.get('source_url') and row.get('value') not in (None,''):
            factsets[row['part_id'],row['field']].append(row)
    exact = defaultdict(dict)
    evidence_sources = defaultdict(set)
    for (pid,field), records in factsets.items():
        values = {normalized_fact(r['value'], field) for r in records}
        if len(values) != 1:
            continue
        kind,value = next(iter(values))
        exact[pid][field] = ','.join(map(str,value)) if kind == 'awg' else value
        evidence_sources[pid].update(str(r.get('source_id') or '') for r in records)
    manifest = catalog()
    research = {}
    for entry in manifest['parts']:
        candidates = [bycode.get(norm(entry['manufacturer'], code)) for code in [entry['part_number'], *entry['aliases']]]
        ids = {p for p in candidates if p}
        if len(ids) == 1:
            research[next(iter(ids))] = entry
    positive = set()
    for _, row in rows(book[S[9]]):
        if row.get('rule_schema') == 'MECHANICAL_V3' and row.get('mechanical_decision') == 'OK':
            positive.update((row['part_id_a'],row['part_id_b']))
    changed = 0
    for pid,(i,row) in originals.items():
        entry = research.get(pid)
        if entry:
            master.cell(i,mh['previous_family_v2'],row.get('family'))
            master.cell(i,mh['previous_evidence_status_v2'],row.get('evidence_status'))
            if not row.get('family') or 'pending' in str(row['family']).lower():
                row['family'] = entry['family']
                master.cell(i,mh['family'],row['family'])
            if row.get('evidence_status') != 'CATALOG_VERIFIED':
                row['evidence_status'] = 'PARTIAL_CATALOG_VERIFIED'
                master.cell(i,mh['evidence_status'],row['evidence_status'])
            remaining = [f.strip() for f in str(row.get('mandatory_missing') or '').split(',') if f.strip() and f.strip() not in exact[pid]]
            row['mandatory_missing'] = ', '.join(remaining)
            master.cell(i,mh['mandatory_missing']).value = row['mandatory_missing'] or None
            url = manifest['sources'][entry['source']][2]
            row['application_catalog_url'] = url
            master.cell(i,mh['application_catalog_url'],url).hyperlink = url
            changed += 1
        coverage = 'SCOPED_RELATION_AVAILABLE' if pid in positive else 'NO_V3_POSITIVE_RELATION'
        master.cell(i,mh['mechanical_coverage_status'],coverage)
    sheet_categories = {
        '04_커넥터': {'CONNECTOR','INSERT'},
        '05_핀접점': {'CONTACT','TERMINAL_LUG','FERRULE'},
        '06_기구글랜드': {'HOOD','HOUSING','FRAME','GLAND','GLAND_ADAPTER','BACKSHELL','CODING_PIN'},
        '07_전선열전대': {'CABLE','RF_CABLE','RF_CONNECTOR','HV_CONNECTOR','THERMOCOUPLE_CONTACT','THERMOCOUPLE_CONNECTOR'},
    }
    details_added = 0
    for sheet,categories in sheet_categories.items():
        ws = book[sheet]
        extend_headers(ws, ['source_ids_v3','application_catalog_url','mechanical_coverage_status'])
        sh = {h:j+1 for j,h in enumerate(headers(ws))}
        existing = {r['part_id']:i for i,r in rows(ws)}
        for pid,(_,row) in originals.items():
            if pid not in existing and row['category'] not in categories:
                continue
            record = dict(row)
            record.update(exact.get(pid,{}))
            record['source_ids_v3'] = ', '.join(sorted(evidence_sources[pid]))
            record['mechanical_coverage_status'] = 'SCOPED_RELATION_AVAILABLE' if pid in positive else 'NO_V3_POSITIVE_RELATION'
            if pid not in existing:
                existing[pid] = append(ws,record)
                details_added += 1
            else:
                i = existing[pid]
                # Existing exact facts are preserved; only nonconflicting evidence and current metadata refresh cells.
                for field in set(exact.get(pid,{})) | {'family','evidence_status','mandatory_missing','application_catalog_url','source_ids_v3','mechanical_coverage_status'}:
                    if field in sh:
                        cell=ws.cell(i,sh[field]);cell.value=record.get(field)
                        if isinstance(cell.value,str):
                            cell.data_type='s'
                            if cell.value.startswith('https://'):cell.hyperlink=cell.value
    append(book[META],{'key':'view_version','value':VIEW_VERSION})
    append(book[META],{'key':'refreshed_master_records','value':changed})
    append(book[META],{'key':'added_detail_rows','value':details_added})
    book.save(path)
    book.close()
    formulas=cache_formulas(path)
    audit_path=path.with_suffix('.audit.json')
    audit=json.loads(audit_path.read_text(encoding='utf-8'))
    audit.update(view_version=VIEW_VERSION,refreshed_master_records=changed,added_detail_rows=details_added,formula_count=formulas)
    audit_path.write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8')
    return audit


if __name__=='__main__':
    print(json.dumps(sync(sys.argv[1] if len(sys.argv)>1 else 'data/harness_parts_db.xlsx'),ensure_ascii=False,indent=2))
