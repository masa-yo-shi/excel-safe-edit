#!/usr/bin/env python3
"""Conservative Excel inspection, approved cell patching and verification."""
import argparse
import datetime as dt
import hashlib
import json
import math
import posixpath
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
import zipfile
import xml.etree.ElementTree as ET

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter
from openpyxl.workbook.properties import CalcProperties

ERRORS = {'#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#SPILL!', '#CALC!'}
PREFIXES = ('xl/drawings/', 'xl/slicers/', 'xl/slicercaches/', 'xl/pivotcache/',
            'xl/pivottables/', 'xl/threadedcomments/', 'xl/persons/', 'customxml/',
            'xl/externallinks/', 'xl/querytables/', 'xl/activex/', 'xl/ctrlprops/',
            'xl/embeddings/', 'xl/model/', 'xl/richdata/', 'xl/comments/',
            'xl/tables/', 'xl/charts/', 'xl/media/', '_xmlsignatures/', 'xl/customdata/')
RISK_NAMES = {'xl/vbaproject.bin', 'xl/connections.xml', 'xl/metadata.xml', 'xl/calcchain.xml'}
RISK_TAGS = {'extLst', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'oleObjects', 'controls',
             'sheetProtection', 'workbookProtection', 'protectedRanges', 'tableParts',
             'pivotTableParts', 'conditionalFormatting', 'dataValidations', 'customSheetViews',
             'customWorkbookViews', 'smartTags', 'webPublishItems', 'externalReferences',
             'phoneticPr', 'rPh', 'AlternateContent'}
# Unknown package parts are intentionally routed to native Excel rather than guessed safe.
SAFE_PART = re.compile(r'(?:\[Content_Types\]\.xml|_rels/\.rels|docProps/(?:app|core|custom)\.xml|'
                       r'xl/(?:workbook\.xml|styles\.xml|sharedStrings\.xml|_rels/workbook\.xml\.rels|'
                       r'theme/theme\d+\.xml|worksheets/sheet\d+\.xml))$', re.I)
COORD = re.compile(r'[A-Z]{1,3}[1-9][0-9]{0,6}$')


def require(ok, message):
    if not ok:
        raise ValueError(message)


def sha(path):
    with open(path, 'rb') as f:
        return hashlib.file_digest(f, 'sha256').hexdigest()


def digest(obj):
    return hashlib.sha256(json.dumps(obj, sort_keys=True, ensure_ascii=False,
                                     allow_nan=False, separators=(',', ':')).encode()).hexdigest()


def read(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))


def write(path, obj):
    with Path(path).open('x', encoding='utf-8') as f:
        json.dump(obj, f, ensure_ascii=False, indent=2, allow_nan=False)
        f.write('\n')


def path_new(path, *sources):
    p = Path(path).resolve()
    require(not p.exists() and all(p != Path(s).resolve() for s in sources),
            f'Output must be a new path: {p}')
    require(p.parent.is_dir(), f'Output parent not found: {p.parent}')
    return p


def serial(v):
    if v is None or isinstance(v, (str, bool, int, float)):
        return v
    if isinstance(v, (dt.date, dt.time, dt.timedelta)):
        return {'python_type': type(v).__name__, 'value': str(v)}
    if hasattr(v, '__dict__') and type(v).__name__ in {'ArrayFormula', 'DataTableFormula'}:
        return {'python_type': type(v).__name__, **dict(v.__dict__)}
    return {'python_type': type(v).__name__, 'value': str(v)}


def state(c):
    if c.value is None:
        return {'type': 'blank', 'value': None}
    return {'type': c.data_type, 'value': serial(c.value)}


def package(path):
    risks, hashes = [], {}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        require(len(names) == len(set(names)), 'Duplicate ZIP entry')
        require(z.testzip() is None, 'Corrupt ZIP member')
        for n in names:
            if n.endswith('/'):
                continue
            b = z.read(n)
            low = n.lower()
            hashes[n] = hashlib.sha256(b).hexdigest()
            if low.startswith(PREFIXES) or low in RISK_NAMES or not SAFE_PART.fullmatch(n):
                risks.append(n)
            if low.endswith(('.xml', '.rels')):
                require(not re.search(br'<!\s*(?:DOCTYPE|ENTITY)', b, re.I), 'Unsafe XML declaration')
                if low == 'xl/workbook.xml' or low.startswith('xl/worksheets/') or low == 'xl/sharedstrings.xml' or low == 'xl/styles.xml':
                    for e in ET.fromstring(b).iter():
                        tag = e.tag.rsplit('}', 1)[-1]
                        if tag in RISK_TAGS and not (tag == 'workbookProtection' and not e.attrib):
                            risks.append(f'{n}::{tag}')
                        if tag == 'f' and e.attrib.get('t') in {'array', 'dataTable', 'shared'}:
                            risks.append(f'{n}::formula-{e.attrib["t"]}')
                        if tag == 'c' and ('cm' in e.attrib or 'vm' in e.attrib):
                            risks.append(f'{n}::cell-metadata')
    return {'parts': hashes, 'risk_markers': sorted(set(risks))}


def load(path, cached=False):
    return load_workbook(path, data_only=cached, keep_vba=Path(path).suffix.lower() == '.xlsm',
                         keep_links=True, rich_text=True)


def formula_refs(v):
    if not isinstance(v, str):
        return None
    try:
        return [t.value for t in Tokenizer(v).items if t.type == 'OPERAND' and t.subtype == 'RANGE']
    except Exception:
        return None


def formula_errors(v):
    if not isinstance(v, str):
        return []
    try:
        tokens = Tokenizer(v).items
        errors = [t.value for t in tokens if t.type == 'OPERAND' and t.subtype == 'ERROR']
        if any(t.type == 'OPERAND' and t.subtype == 'RANGE' and '#REF!' in t.value for t in tokens):
            errors.append('#REF!')
        return sorted(set(errors))
    except Exception:
        return []


def xml_obj(obj):
    return ET.tostring(obj.to_tree(), encoding='unicode') if obj is not None else None


def dimension(d):
    return {'attributes': dict(d), 'style': list(d._style) if d.has_style else None}


def snapshot(path):
    p = Path(path)
    require(p.suffix.lower() in {'.xlsx', '.xlsm'}, 'Only .xlsx/.xlsm supported')
    before = sha(p)
    pkg = package(p)
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter('always')
        wb, cache = load(p), load(p, True)
        try:
            sheets, cells, formulas, errors, missing = {}, {}, {}, [], []
            for ws in wb.worksheets:
                cs = cache[ws.title]
                entries, candidates = {}, {}
                # Sparse scan: avoid iterating millions of formatting-only blank coordinates.
                for (r, col), c in sorted(ws._cells.items()):
                    if isinstance(c, MergedCell):
                        continue
                    k = c.coordinate
                    s = state(c)
                    if c.value is not None or c.has_style or c.comment or c.hyperlink:
                        entries[k] = {'state': s, 'style': list(c._style) if c.has_style else None,
                                      'number_format': c.number_format,
                                      'comment': None if not c.comment else [c.comment.author, c.comment.text],
                                      'hyperlink': None if not c.hyperlink else [c.hyperlink.target, c.hyperlink.location]}
                    if r <= 20 and c.value is not None:
                        candidates.setdefault(r, []).append({'cell': k, **s})
                    if type(c.value).__name__ == 'CellRichText':
                        pkg['risk_markers'].append(f'{ws.title}!{k}: rich text')
                    if c.data_type == 'f':
                        cv = cs[k]
                        key = f'{ws.title}!{k}'
                        formulas[key] = {'sheet': ws.title, 'cell': k, 'formula': s['value'],
                                         'cache': state(cv), 'reference_tokens': formula_refs(c.value)}
                        if cv.value is None:
                            missing.append(key)
                        if cv.data_type == 'e':
                            errors.append([ws.title, k, 'cached', cv.value])
                        for e in formula_errors(c.value):
                            errors.append([ws.title, k, 'formula_token', e])
                    elif c.data_type == 'e':
                        errors.append([ws.title, k, 'literal', c.value])
                ranked = sorted(candidates, key=lambda r: (-sum(x['type'] == 's' for x in candidates[r]), r))[:3]
                sheets[ws.title] = {'max_row': ws.max_row, 'max_column': ws.max_column,
                    'state': ws.sheet_state, 'merged_ranges': sorted(map(str, ws.merged_cells.ranges)),
                    'header_candidates': [{'row': r, 'cells': candidates[r]} for r in ranked],
                    'freeze_panes': ws.freeze_panes, 'auto_filter': xml_obj(ws.auto_filter),
                    'row_dimensions': {str(k): dimension(v) for k, v in ws.row_dimensions.items()},
                    'column_dimensions': {str(k): dimension(v) for k, v in ws.column_dimensions.items()},
                    'sheet_format': xml_obj(ws.sheet_format), 'sheet_properties': xml_obj(ws.sheet_properties),
                    'views': xml_obj(ws.views), 'page_margins': xml_obj(ws.page_margins),
                    'page_setup': xml_obj(ws.page_setup), 'print_options': xml_obj(ws.print_options),
                    'print_area': str(ws.print_area), 'print_title_rows': ws.print_title_rows,
                    'print_title_cols': ws.print_title_cols,
                    'defined_names': {k: xml_obj(v) for k, v in ws.defined_names.items()}}
                cells[ws.title] = entries
            report = {'schema': 1, 'source': str(p.resolve()), 'sha256': before,
                      'suffix': p.suffix.lower(), 'sheet_order': wb.sheetnames, 'sheets': sheets,
                      'defined_names': {k: xml_obj(v) for k, v in wb.defined_names.items()},
                      'cells': cells, 'formulas': formulas, 'errors': sorted(errors),
                      'missing_formula_caches': sorted(missing), 'package': pkg,
                      'calc_properties': xml_obj(wb.calculation), 'epoch': str(wb.epoch),
                      'style_tables': {'fonts': [xml_obj(x) for x in wb._fonts],
                                       'fills': [xml_obj(x) for x in wb._fills],
                                       'borders': [xml_obj(x) for x in wb._borders],
                                       'alignments': [xml_obj(x) for x in wb._alignments],
                                       'protections': [xml_obj(x) for x in wb._protections],
                                       'number_formats': list(wb._number_formats)},
                      'warnings': sorted(set(str(w.message) for w in caught))}
        finally:
            wb.close(); cache.close()
    require(sha(p) == before, 'Source changed during inspection')
    if set(report['sheet_order']) != set(sheets):
        pkg['risk_markers'].append('Non-worksheet sheet')
    if report['suffix'] == '.xlsm':
        pkg['risk_markers'].append('Macro-enabled container: native route only')
    if report['warnings']:
        pkg['risk_markers'].append('openpyxl load warning')
    pkg['risk_markers'] = sorted(set(pkg['risk_markers']))
    return report


def observed(report, sheet, cell):
    return report['cells'][sheet].get(cell, {}).get('state', {'type': 'blank', 'value': None})


def validate_after(x):
    require(isinstance(x, dict) and set(x) == {'type', 'value'}, 'after requires type and value')
    t, v = x['type'], x['value']
    require(t in {'blank', 's', 'n', 'b', 'f'}, f'Unsupported value type: {t}')
    if t == 'blank': require(v is None, 'blank requires null')
    if t == 's': require(isinstance(v, str) and 0 < len(v) <= 32767, 'Nonempty string <=32767 chars required')
    if t == 'b': require(type(v) is bool, 'Boolean required')
    if t == 'n': require(type(v) in {int, float} and math.isfinite(v) and abs(v) <= 999999999999999 and (v == 0 or abs(v) >= 2.2250738585072014e-308) and float(format(v, '.15g')) == v, 'Number must fit Excel 15-digit precision')
    if t == 'f': require(isinstance(v, str) and v.startswith('=') and 1 < len(v) <= 8192 and not formula_errors(v), 'Valid = formula without explicit error tokens required')


def build_plan(report, request):
    require(set(request) <= {'changes', 'recalculate'}, 'Unknown request field')
    require(type(request.get('recalculate', False)) is bool, 'recalculate must be boolean')
    require(isinstance(request.get('changes'), list) and request['changes'], 'Nonempty changes required')
    seen, changes = set(), []
    for item in request['changes']:
        require(set(item) <= {'sheet', 'cell', 'after', 'reason', 'impact', 'allow_formula_overwrite'}, 'Unknown change field')
        s, c = item['sheet'], item['cell']
        require(s in report['sheets'] and isinstance(c, str) and COORD.fullmatch(c), 'Unknown sheet or invalid cell')
        r, col = coordinate_to_tuple(c)
        require(r <= 1048576 and col <= 16384, 'Outside Excel bounds')
        require((s, c) not in seen, 'Duplicate target')
        seen.add((s, c))
        from openpyxl.worksheet.cell_range import CellRange
        for merged in report['sheets'][s]['merged_ranges']:
            rg = CellRange(merged)
            require(c not in rg or (r, col) == (rg.min_row, rg.min_col), 'Merged non-anchor target')
        old, new = observed(report, s, c), item['after']
        validate_after(new)
        require(old != new, 'No-op change')
        require(all(isinstance(item.get(k), str) and item[k].strip() for k in ('reason', 'impact')), 'Reason and impact required')
        allow = item.get('allow_formula_overwrite', False)
        require(type(allow) is bool, 'allow_formula_overwrite must be boolean')
        require(not (old['type'] == 'f' and new['type'] != 'f') or allow, 'Formula replacement requires explicit permission')
        changes.append({**item, 'before': old, 'allow_formula_overwrite': allow})
    risks = report['package']['risk_markers']
    p = {'schema': 1, 'source_sha256': report['sha256'], 'suffix': report['suffix'],
         'inspection_digest': digest(report), 'route': 'patch_only' if risks else 'openpyxl',
         'risk_markers': risks, 'recalculate': request.get('recalculate', False), 'changes': changes}
    p['approval_sha256'] = digest(p)
    return p


def check_plan(source, inspect_file, plan_file, approval=None):
    report, plan = read(inspect_file), read(plan_file)
    require(sha(source) == report['sha256'], 'Source differs from inspected file')
    fresh = snapshot(source)
    # Permit moving an identical source to another path.
    fresh['source'] = report['source']
    require(digest(fresh) == digest(report), 'Inspection stale or modified; rerun inspect')
    req = {'recalculate': plan['recalculate'], 'changes': [{k: v for k, v in c.items() if k != 'before'} for c in plan['changes']]}
    require(build_plan(report, req) == plan, 'Plan differs from reconstructed plan')
    if approval is not None:
        require(approval == plan['approval_sha256'], 'Approval digest mismatch')
    return report, plan


def publish(src, dst):
    # Exclusive creation: do not replace a pre-existing output.
    with open(src, 'rb') as a, open(dst, 'xb') as b:
        shutil.copyfileobj(a, b)


def compare(original, result, plan):
    issues = []
    targets = {(x['sheet'], x['cell']): x for x in plan['changes']}
    for key in ('sheet_order', 'defined_names', 'style_tables', 'epoch'):
        if original[key] != result[key]: issues.append(f'Changed {key}')
    if original['suffix'] != result['suffix']: issues.append('Extension changed')
    for s in original['sheets']:
        if s not in result['sheets']: continue
        excluded = {'max_row', 'max_column', 'header_candidates'}
        if any(original['sheets'][s][k] != result['sheets'][s][k] for k in original['sheets'][s] if k not in excluded):
            issues.append(f'Changed sheet structure: {s}')
        a, b = original['cells'][s], result['cells'][s]
        for c in sorted(set(a) | set(b) | {c for ss, c in targets if ss == s}):
            if (s, c) in targets:
                if observed(result, s, c) != targets[s, c]['after']:
                    issues.append(f'Target mismatch: {s}!{c}')
                default = {'style': None, 'number_format': 'General', 'comment': None, 'hyperlink': None}
                am = {k: v for k, v in a.get(c, default).items() if k != 'state'}
                bm = {k: v for k, v in b.get(c, default).items() if k != 'state'}
                if am != bm: issues.append(f'Target metadata changed: {s}!{c}')
            elif a.get(c) != b.get(c): issues.append(f'Unplanned cell change: {s}!{c}')
    before_parts, after_parts = original['package']['parts'], result['package']['parts']
    # openpyxl may inline shared strings; only this known removal is permitted.
    removed = sorted(set(before_parts) - set(after_parts) - {'xl/sharedStrings.xml'})
    added = sorted(set(after_parts) - set(before_parts))
    if removed: issues.append(f'Package parts removed: {removed}')
    if added: issues.append(f'Package parts added: {added}')
    for n, h in before_parts.items():
        if (n.startswith('xl/theme/') or n == 'docProps/custom.xml' or not SAFE_PART.fullmatch(n)) and after_parts.get(n) != h:
            issues.append(f'Protected part changed: {n}')
    if result['warnings']: issues.append('Result load warnings')
    if plan['route'] == 'openpyxl' and not result['calc_properties']:
        issues.append('Calculation properties missing')
    new_risks = sorted(set(result['package']['risk_markers']) - set(original['package']['risk_markers']))
    if new_risks: issues.append(f'New risk markers: {new_risks}')
    removed_risks = sorted(set(original['package']['risk_markers']) - set(result['package']['risk_markers']))
    if removed_risks: issues.append(f'Removed risk markers: {removed_risks}')
    new_errors = sorted(set(map(tuple, result['errors'])) - set(map(tuple, original['errors'])))
    if new_errors: issues.append('New Excel errors')
    return {'status': 'FAIL' if issues else ('CACHE_UNVERIFIED' if result['missing_formula_caches'] else 'STRUCTURE_PASS'),
            'issues': issues, 'target_count': len(targets), 'new_errors': new_errors,
            'original_errors': original['errors'], 'result_errors': result['errors'],
            'missing_formula_caches': result['missing_formula_caches'],
            'lost_formula_caches': sorted((set(result['missing_formula_caches']) & set(original['formulas'])) - set(original['missing_formula_caches'])),
            'formula_count_before': len(original['formulas']), 'formula_count_after': len(result['formulas']),
            'result_formula_caches': result['formulas'], 'removed_parts': removed, 'added_parts': added,
            'changed_parts': sorted(n for n in set(before_parts) & set(after_parts) if before_parts[n] != after_parts[n]),
            'source_sha256': original['sha256'], 'result_sha256': result['sha256'],
            'cache_note': 'Present caches are not proof of fresh or correct calculation. Missing/empty caches are unverified.'}


def apply(source, inspect_file, plan_file, approval, output, report_path):
    dst = path_new(output, source, inspect_file, plan_file)
    rp = path_new(report_path, source, inspect_file, plan_file, dst)
    original, plan = check_plan(source, inspect_file, plan_file, approval)
    require(plan['route'] == 'openpyxl', 'Patch-only route: do not save using openpyxl')
    require(dst.suffix.lower() == plan['suffix'], 'Output extension mismatch')
    with tempfile.TemporaryDirectory() as td:
        candidate = Path(td) / ('candidate' + dst.suffix)
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter('always')
            wb = load(source)
            try:
                for x in plan['changes']:
                    c = wb[x['sheet']][x['cell']]
                    t, v = x['after']['type'], x['after']['value']
                    c.value = v
                    if t == 's': c.data_type = 's'  # literal = or #REF! stays text
                if wb.calculation is None: wb.calculation = CalcProperties()
                wb.calculation.fullCalcOnLoad = True
                wb.calculation.forceFullCalc = True
                wb.save(candidate)
            finally:
                wb.close()
        result = snapshot(candidate)
        rep = compare(original, result, plan)
        calc = ET.fromstring(result['calc_properties'])
        if calc.attrib.get('fullCalcOnLoad') not in {'1', 'true'} or calc.attrib.get('forceFullCalc') not in {'1', 'true'}:
            rep['issues'].append('Recalculation flags missing')
        if caught: rep['issues'].append('openpyxl edit warnings: ' + '; '.join(str(w.message) for w in caught))
        if rep['issues']: rep['status'] = 'FAIL'
        require(sha(source) == original['sha256'], 'Source changed during editing')
        write(rp, rep)
        require(rep['status'] != 'FAIL', f'Candidate rejected; see {rp}')
        publish(candidate, dst)


def verify(source, inspect_file, plan_file, result, report_path):
    original, plan = check_plan(source, inspect_file, plan_file)
    rp = path_new(report_path, source, inspect_file, plan_file, result)
    rep = compare(original, snapshot(result), plan)
    require(sha(source) == original['sha256'], 'Source changed during verification')
    write(rp, rep)
    require(rep['status'] != 'FAIL', f'Verification failed; see {rp}')


NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKGREL = 'http://schemas.openxmlformats.org/package/2006/relationships'


def worksheet_parts(z):
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    mapping = {}
    for r in rels.findall(f'{{{PKGREL}}}Relationship'):
        t = r.attrib['Target']
        mapping[r.attrib['Id']] = t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join('xl', t))
    return {s.attrib['name']: mapping[s.attrib[f'{{{REL}}}id']] for s in wb.findall(f'{{{NS}}}sheets/{{{NS}}}sheet')}


def formula_cells(root):
    return {c.attrib['r']: c for c in root.iter(f'{{{NS}}}c') if c.find(f'{{{NS}}}f') is not None}


def transplant_caches(edited, donor, destination, prior, calculated):
    # The donor is never delivered. Check all input and formula values before using caches.
    require(prior['sheet_order'] == calculated['sheet_order'] and prior['epoch'] == calculated['epoch'], 'Donor sheet order or epoch differs')
    require(set(prior['formulas']) == set(calculated['formulas']), 'Donor formula set differs')
    for s in prior['sheets']:
        a, b = prior['cells'][s], calculated['cells'][s]
        for c in set(a) | set(b):
            require(observed(prior, s, c) == observed(calculated, s, c), f'Donor value/formula differs: {s}!{c}')
    require(not calculated['missing_formula_caches'], 'Donor has missing formula caches')
    # Only copy scalar v text and the corresponding cell type; never donor XML/layout.
    # Use the existing openpyxl-produced XML and replace formula cell chunks only.
    pattern = re.compile(rb'<c(?=[\s>])[^>]*?(?:/>|>.*?</c>)', re.S)
    with zipfile.ZipFile(edited) as a, zipfile.ZipFile(donor) as b, zipfile.ZipFile(destination, 'x') as out:
        am, bm = worksheet_parts(a), worksheet_parts(b)
        by_path = {v: k for k, v in am.items()}
        for info in a.infolist():
            data = a.read(info.filename)
            if info.filename in by_path:
                sheet = by_path[info.filename]
                src_cells = formula_cells(ET.fromstring(data))
                donor_cells = formula_cells(ET.fromstring(b.read(bm[sheet])))
                require(set(src_cells) == set(donor_cells), 'Donor XML formula cells differ')
                touched = set()
                def replace(match):
                    chunk = match.group()
                    # Extract coordinate from start tag only. Non-formula cells are unchanged.
                    head, sep, rest = chunk.partition(b'>')
                    coord = re.search(rb'\br="([A-Z]+[0-9]+)"', head)
                    if not coord or coord.group(1).decode() not in src_cells:
                        return chunk
                    c = coord.group(1).decode()
                    require(c not in touched, 'Duplicate formula cell in XML')
                    require(re.search(rb'<f(?:\s[^>]*)?>.*?</f>', rest, re.S) is not None, 'Unsupported formula XML')
                    dv = donor_cells[c].find(f'{{{NS}}}v')
                    typ = donor_cells[c].attrib.get('t', 'n')
                    require(typ in {'n', 'b', 'str', 'e', 'd'} and dv is not None and dv.text is not None, 'Unsupported donor cache type')
                    from xml.sax.saxutils import escape
                    value = escape(dv.text).encode('utf-8')
                    # Only one standard scalar value element is allowed.
                    rest, count = re.subn(rb'<v(?:\s[^>]*)?\s*/>|<v(?:\s[^>]*)?>.*?</v>', lambda _: b'<v>' + value + b'</v>', rest, flags=re.S)
                    require(count == 1, 'Unsupported existing cache XML')
                    head = re.sub(rb'\s+t="[^"]*"', b'', head) + b' t="' + typ.encode() + b'"'
                    touched.add(c)
                    return head + sep + rest
                data = pattern.sub(replace, data)
                require(touched == set(src_cells), 'Not all formula caches patched; unsupported worksheet XML')
                ET.fromstring(data)
            out.writestr(info, data)


def recalc(source, inspect_file, plan_file, approval, edited, output, report_path, timeout):
    dst = path_new(output, source, inspect_file, plan_file, edited)
    rp = path_new(report_path, source, inspect_file, plan_file, edited, dst)
    original, plan = check_plan(source, inspect_file, plan_file, approval)
    require(plan['route'] == 'openpyxl' and plan['recalculate'] and plan['suffix'] == '.xlsx', 'Recalculation not approved or unsafe')
    require(dst.suffix.lower() == '.xlsx', 'Recalculation output must be .xlsx')
    prior = snapshot(edited)
    require(not prior['package']['risk_markers'], 'Risky recalculation input')
    # Recalculation is only for trusted local data; reject obvious external/DDE formulas.
    external = re.compile(r'WEBSERVICE|HYPERLINK|RTD\s*\(|DDE|STOCKHISTORY|IMPORTXML|https?://|\||\[[^]]+\]', re.I)
    require(not any(external.search(str(f['formula'])) for f in prior['formulas'].values()), 'External or DDE-like formula; native isolated route required')
    require(not prior['defined_names'] and not any(s['defined_names'] for s in prior['sheets'].values()), 'Defined names require native recalculation review')
    require(compare(original, prior, plan)['status'] != 'FAIL', 'Edited workbook failed verification')
    office = shutil.which('soffice') or shutil.which('libreoffice')
    require(office, 'LibreOffice not available; use native Excel or report unverified caches')
    with tempfile.TemporaryDirectory() as td:
        root = Path(td); inp = root / 'input'; out = root / 'output'; inp.mkdir(); out.mkdir()
        src = inp / 'recalc.xlsx'; shutil.copyfile(edited, src)
        proc = subprocess.run([office, '-env:UserInstallation=' + (root / 'profile').as_uri(),
                               '--headless', '--convert-to', 'xlsx', '--outdir', str(out), str(src)],
                              capture_output=True, text=True, timeout=timeout, check=False)
        candidate = out / src.name
        require(proc.returncode == 0 and candidate.is_file(), f'LibreOffice failed: {proc.stderr}')
        calculated = snapshot(candidate)
        patched = root / 'cache-only.xlsx'
        try:
            transplant_caches(edited, candidate, patched, prior, calculated)
            result = snapshot(patched)
            rep = compare(original, result, plan)
            if any(result['formulas'][k]['cache'] != calculated['formulas'][k]['cache'] for k in result['formulas']):
                rep['issues'].append('Transplanted cache differs from donor')
            if result['missing_formula_caches']: rep['issues'].append('Missing caches after recalculation')
        except Exception as exc:
            rep = compare(original, calculated, plan)
            rep['issues'].append(f'Cache transfer rejected: {exc}')
        rep['engine'] = 'LibreOffice (scalar caches only)'; rep['engine_stdout'] = proc.stdout; rep['engine_stderr'] = proc.stderr
        rep['donor_changed_parts'] = compare(original, calculated, plan)['changed_parts']
        if rep['issues']: rep['status'] = 'FAIL'
        else: rep['status'] = 'RECALCULATED_STRUCTURE_PASS'
        require(sha(source) == original['sha256'] and sha(edited) == prior['sha256'], 'Input changed during recalculation')
        write(rp, rep)
        require(rep['status'] != 'FAIL', f'Recalculation candidate rejected; keep edited workbook. See {rp}')
        publish(patched, dst)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    subs = ap.add_subparsers(dest='cmd', required=True)
    def sub(name, options):
        p = subs.add_parser(name)
        for key in options: p.add_argument('--' + key, required=True)
        return p
    sub('inspect', ['source', 'out'])
    sub('plan', ['source', 'inspection', 'request', 'out'])
    sub('apply', ['source', 'inspection', 'plan', 'approve', 'out', 'report'])
    sub('verify', ['source', 'inspection', 'plan', 'result', 'report'])
    sub('recalc', ['source', 'inspection', 'plan', 'approve', 'edited', 'out', 'report']).add_argument('--timeout', type=int, default=120)
    a = ap.parse_args()
    try:
        if a.cmd == 'inspect': write(path_new(a.out, a.source), snapshot(a.source))
        elif a.cmd == 'plan':
            r = read(a.inspection)
            require(sha(a.source) == r['sha256'], 'Source changed; rerun inspect')
            write(path_new(a.out, a.source, a.inspection, a.request), build_plan(r, read(a.request)))
        elif a.cmd == 'apply': apply(a.source, a.inspection, a.plan, a.approve, a.out, a.report)
        elif a.cmd == 'verify': verify(a.source, a.inspection, a.plan, a.result, a.report)
        elif a.cmd == 'recalc': recalc(a.source, a.inspection, a.plan, a.approve, a.edited, a.out, a.report, a.timeout)
        print('OK:', a.cmd)
    except Exception as e:
        print(f'STOP: {type(e).__name__}: {e}', file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
