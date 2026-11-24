#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETAS DCM – DFC / PCode Analyzer

Features
- Reads an ETAS/DAMOS DCM file dynamically.
- Extracts DFC_xxx events and their DTCO / FTB / 3-byte PCode.
- Dynamically discovers every FESTWERT calibration/configuration whose name
  references the same DFC_xxx.
- Main GUI has two views: DCM Information and DFC Overview.
- DFC Configuration opens in a separate window.
- No DCM comparison functionality.
- DFC / DFES_DTCO / DFES_FaultTyp matching is case-insensitive.

Excel output sheets:
1. DCM Information
2. DFC Overview
3. DFC Configuration

HTML output contains the same three views with client-side filtering.
"""

import argparse
import html
import re
import sys
from pathlib import Path
from datetime import datetime

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except Exception:
    tk = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None


BLOCK_RE = re.compile(r'(?ims)^\s*FESTWERT\s+([^\s]+).*?^\s*END\s*$')
LANG_RE = re.compile(r'(?im)^\s*LANGNAME\s+"(.*?)"\s*$')
VALUE_RE = re.compile(r'(?im)^\s*WERT\s+([^\s]+)\s*$')
TEXT_RE = re.compile(r'(?im)^\s*TEXT\s+"(.*?)"\s*$')
UNIT_RE = re.compile(r'(?im)^\s*EINHEIT_W\s+"(.*?)"\s*$')
FUNC_RE = re.compile(r'(?im)^\s*FUNKTION\s+([^\s]+)\s*$')
DTCO_RE = re.compile(r'(?i)^DFES_DTCO\.DFC_(.+?)_C$')
FAULT_RE = re.compile(r'(?i)^DFES_FaultTyp\.DFC_(.+?)_C$')
DFC_TOKEN_RE = re.compile(r'(?i)(?:^|[._])DFC_([A-Za-z0-9][A-Za-z0-9_]*)')


def unquote_dcm_string(s):
    return s.replace(r'\"', '"').replace(r'\\', '\\').strip()


def read_text(path):
    raw = Path(path).read_bytes()
    for enc in ('iso-8859-1', 'cp1252', 'utf-8'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode('iso-8859-1', errors='replace')


def parse_number(v):
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except Exception:
        return v


def to_u16(value):
    try:
        n = int(round(float(value)))
        if 0 <= n <= 0xFFFF:
            return n
    except Exception:
        pass
    return None


def to_u8(value):
    try:
        n = int(round(float(value)))
        if 0 <= n <= 0xFF:
            return n
    except Exception:
        pass
    return None


def make_pcode(dtco, fault_type):
    d = to_u16(dtco)
    f = to_u8(fault_type)
    if d is None or f is None:
        return None
    return f'{d:04X}{f:02X}'


def extract_blocks(text):
    """Fast line-oriented extraction of FESTWERT blocks."""
    blocks = {}
    current_name = None
    current = []
    for line in text.splitlines():
        m = re.match(r'^\s*FESTWERT\s+([^\s]+)', line, re.I)
        if m:
            if current_name is not None:
                blocks[current_name] = '\n'.join(current)
            current_name = m.group(1).strip()
            current = [line]
            continue
        if current_name is not None:
            current.append(line)
            if re.match(r'^\s*END\s*$', line, re.I):
                blocks[current_name] = '\n'.join(current)
                current_name = None
                current = []
    if current_name is not None:
        blocks[current_name] = '\n'.join(current)
    return blocks


def parse_block(body):
    lm = LANG_RE.search(body)
    vm = VALUE_RE.search(body)
    tm = TEXT_RE.search(body)
    um = UNIT_RE.search(body)
    fm = FUNC_RE.search(body)
    return {
        'langname': unquote_dcm_string(lm.group(1)) if lm else '',
        'value': parse_number(vm.group(1)) if vm else '',
        'text': unquote_dcm_string(tm.group(1)) if tm else '',
        'unit': unquote_dcm_string(um.group(1)) if um else '',
        'function': fm.group(1).strip() if fm else '',
    }


def clean_dfc_description(desc):
    if not desc:
        return ''
    return desc.strip()


def normalize_dfc_name(name):
    return name.upper()


def find_dfc_candidates(blocks):
    result = {}

    for full_name, body in blocks.items():
        md = DTCO_RE.match(full_name)
        mf = FAULT_RE.match(full_name)
        if not (md or mf):
            continue

        dfc = (md.group(1) if md else mf.group(1)).strip()
        key = normalize_dfc_name(dfc)
        parsed = parse_block(body)
        rec = result.setdefault(key, {
            'DFC': dfc,
            'DTCO': None,
            'FaultType': None,
            'Description': '',
        })

        if md:
            rec['DTCO'] = parsed['value']
        else:
            rec['FaultType'] = parsed['value']

        if parsed['langname'] and not rec['Description']:
            rec['Description'] = clean_dfc_description(parsed['langname'])

    rows = []
    for rec in sorted(result.values(), key=lambda x: x['DFC'].upper()):
        pcode = make_pcode(rec['DTCO'], rec['FaultType'])
        dtco = to_u16(rec['DTCO'])
        ftb = to_u8(rec['FaultType'])
        rows.append({
            'DFC': rec['DFC'],
            'Description': rec['Description'],
            'DTCO_Hex': f'0x{dtco:04X}' if dtco is not None else '',
            'FaultType_Hex': f'0x{ftb:02X}' if ftb is not None else '',
            'PCode_3Byte': f'0x{pcode}' if pcode else '',
        })
    return rows


def _candidate_dfc_tokens(parameter_name):
    """Yield candidate DFC identifiers from dot-qualified FESTWERT names."""
    for m in re.finditer(r'(?i)(?:^|\.)DFC_([^\.\s]+)', parameter_name):
        token = m.group(1)
        if token.upper().endswith('_C'):
            token = token[:-2]
        yield token


def format_hex_value(value, width=0):
    """Format numeric DCM calibration values as hexadecimal; keep text unchanged."""
    try:
        n = int(round(float(value)))
        if n < 0:
            return str(value)
        return f'0x{n:0{width}X}' if width else f'0x{n:X}'
    except Exception:
        return str(value) if value is not None else ''


def parse_text_array_block(body):
    """Return TEXT-array entries in order from a FESTWERTEBLOCK."""
    entries = []
    for line in body.splitlines():
        if not re.match(r'^\s*TEXT\b', line, re.I):
            continue
        entries.extend(unquote_dcm_string(x) for x in re.findall(r'"((?:\\.|[^"\\])*)"', line))
    return entries



def extract_dinh_array_blocks(text, prefix):
    """Extract TEXT-array entries from DINH_FId / DINH_Lim FESTWERTEBLOCKs."""
    result = {}
    pat = re.compile(
        rf'(?ims)^\s*FESTWERTEBLOCK\s+({re.escape(prefix)}\.DFC_([^\s]+?)_CA)\s+\d+.*?^\s*END\s*$'
    )
    for m in pat.finditer(text):
        entries = []
        for line in m.group(0).splitlines():
            if re.match(r'^\s*TEXT\b', line, re.I):
                entries.extend(unquote_dcm_string(x) for x in re.findall(r'"((?:\\.|[^"\\])*)"', line))
        result[normalize_dfc_name(m.group(2).strip())] = {
            'DFC': m.group(2).strip(),
            'Parameter': m.group(1).strip(),
            'Values': entries,
        }
    return result


def extract_dinh_assessment(text, dfc_rows):
    """
    Consolidate DINH assessment to exactly one row per DFC.
    FIDs and their corresponding inhibit limits are kept positionally paired.
    """
    fids = extract_dinh_array_blocks(text, 'DINH_FId')
    lims = extract_dinh_array_blocks(text, 'DINH_Lim')
    rows = []

    for row in dfc_rows:
        dfc = row['DFC']
        key = normalize_dfc_name(dfc)
        fv = fids.get(key, {}).get('Values', [])
        lv = lims.get(key, {}).get('Values', [])
        count = max(len(fv), len(lv))

        pairs = []
        for i in range(count):
            fid = fv[i] if i < len(fv) else ''
            lim = lv[i] if i < len(lv) else ''
            if fid or lim:
                pairs.append(f"{fid}  |  {lim}".strip())

        rows.append({
            'DFC': f'DFC_{dfc}',
            'Inhibitable FIDs and Limit Conditions': '\n'.join(pairs),
            'FID Count': len([x for x in fv if x]),
        })

    return rows


def extract_fault_class_priority_map(text):
    """Map DFES_Cls values (X-axis/index) to DFES_xClsPrio_CA TEXT values (Y-axis)."""
    m = re.search(r'(?ims)^\s*FESTWERTEBLOCK\s+DFES_xClsPrio_CA\b.*?^\s*END\s*$', text)
    if not m:
        return {}
    entries = parse_text_array_block(m.group(0))
    return {idx: value for idx, value in enumerate(entries)}


def _dfc_parameter_block(blocks, prefix, dfc):
    """Find PREFIX.DFC_xxx_C case-insensitively, returning parsed block data."""
    target = f'{prefix}.DFC_{dfc}_C'.upper()
    for name, body in blocks.items():
        if name.upper() == target:
            return parse_block(body)
    return None


def extract_dfc_configuration_summary(blocks, dfc_rows, text):
    """Build one configuration row per DFC using the four requested calibrations."""
    priority_map = extract_fault_class_priority_map(text)
    rows = []
    for dfc_row in dfc_rows:
        dfc = dfc_row['DFC']
        ctl = _dfc_parameter_block(blocks, 'DFC_CtlMsk', dfc)
        dis = _dfc_parameter_block(blocks, 'DFC_DisblMsk', dfc)
        cls = _dfc_parameter_block(blocks, 'DFES_Cls', dfc)

        ctl_val = str(ctl['value']) if ctl else ''
        dis_val = str(dis['value']) if dis else ''
        cls_val = str(cls['value']) if cls else ''

        class_num = to_u8(cls['value']) if cls else None
        priority = priority_map.get(class_num, '') if class_num is not None else ''

        rows.append({
            'DFC': f'DFC_{dfc}',
            'Control Mask': ctl_val,
            'Disable Mask': dis_val,
            'DFC Class': cls_val,
            'Static Priority and Tester Visibility Class': priority,
        })
    return rows


def extract_dfc_configurations(blocks, dfc_rows):
    """Dynamically collect every FESTWERT associated with each known DFC."""
    dfc_lookup = {row['DFC'].upper(): row['DFC'] for row in dfc_rows}
    configs = []

    for parameter_name, body in blocks.items():
        matched = None
        for candidate in _candidate_dfc_tokens(parameter_name):
            actual = dfc_lookup.get(candidate.upper())
            if actual:
                matched = actual
                break
        if not matched:
            continue

        p = parse_block(body)
        marker = re.search(rf'(?i)(?:^|\.)(DFC_{re.escape(matched)})(?=[._]|$)', parameter_name)
        group = parameter_name[:marker.start(1)].rstrip('._') if marker else parameter_name.split('.', 1)[0]
        configs.append({
            'DFC': f'DFC_{matched}',
            'Parameter': parameter_name,
            'Group': group,
            'Long Name': p['langname'],
            'Value': p['value'],
            'Unit': p['unit'],
            'Function': p['function'],
            'Text': p['text'],
        })

    configs.sort(key=lambda x: (x['DFC'].upper(), x['Parameter'].upper()))
    return configs

def extract_metadata(text, path):
    def meta(pattern):
        m = re.search(pattern, text, re.I | re.M)
        return m.group(1).strip() if m else ''

    raw_dataset = meta(r'^\s*\*\s*Dataset:\s*(.+)$')
    # ETAS may store Dataset as a hierarchy/path. Show only the leaf dataset name
    # so a path such as A\B is not displayed as a duplicated dataset.
    raw_dataset = raw_dataset.replace("/", "\\")
    dataset_parts = [p.strip() for p in raw_dataset.split("\\") if p.strip()]
    dataset_name = dataset_parts[-1] if dataset_parts else raw_dataset.strip()

    return {
        'Input file': path.name,
        'File size (MB)': round(path.stat().st_size / (1024 * 1024), 2),
        'Software Version': meta(r'^\s*\*\s*Version:\s*(.+)$'),
        'Dataset': dataset_name,
        'ECU': meta(r'^\s*\*\s*ECU:\s*(.+)$'),
        'CPU type': meta(r'^\s*\*\s*CPU type:\s*(.+)$'),
        'Created by': meta(r'^\s*\*\s*Created by\s+(.+)$'),
        'Creation date': meta(r'^\s*\*\s*Creation date:\s*(.+)$'),
    }




DSM_SCOPE_RE = re.compile(r'(?i)(?:DFC_|FID_|DINH_|DSMAppl_|DSMAD|Dsmad|SMAD|DIUMPR|IUMPR|INHIB|DFES_(?:DTCO|FaultTyp|Cls))')
DSM_BLOCK_TYPES = (
    'FESTWERT', 'FESTWERTEBLOCK', 'FESTKENNLINIE', 'FESTKENNFELD',
    'KENNLINIE', 'KENNFELD', 'STUETZSTELLENVERTEILUNG',
    'GRUPPENKENNLINIE', 'GRUPPENKENNFELD',
)
DSM_BLOCK_HEADER_RE = re.compile(
    r'(?i)^\s*(' + '|'.join(map(re.escape, DSM_BLOCK_TYPES)) + r')\s+(\S+)'
)


def extract_all_comparison_blocks(path):
    """Read supported DCM calibration/data blocks, including arrays, curves and maps."""
    source = read_text(path)
    blocks = {}
    current_name = current_type = None
    current_lines = []
    for line in source.splitlines():
        match = DSM_BLOCK_HEADER_RE.match(line)
        if match:
            if current_name:
                blocks[current_name] = {'kind': current_type, 'body': '\n'.join(current_lines)}
            current_type, current_name = match.group(1).upper(), match.group(2).strip()
            current_lines = [line]
            continue
        if current_name:
            current_lines.append(line)
            if re.match(r'^\s*END\s*$', line, re.I):
                blocks[current_name] = {'kind': current_type, 'body': '\n'.join(current_lines)}
                current_name = current_type = None
                current_lines = []
    if current_name:
        blocks[current_name] = {'kind': current_type, 'body': '\n'.join(current_lines)}
    return blocks


def canonical_block_payload(block):
    """Return calibration data only, excluding descriptions, units and other metadata."""
    cleaned = []
    # Scalar values and curve/map/array axes are represented by WERT, ST/X, ST/Y.
    # TEXT is retained for DINH_FId / DINH_Lim and other textual calibration arrays.
    data_re = re.compile(r'^\s*(?:WERT|ST/X|ST/Y|TEXT|WERTELIST|ST/X_LIST|ST/Y_LIST)\b', re.I)
    for line in block.splitlines()[1:]:
        if re.match(r'^\s*END\s*$', line, re.I):
            continue
        if not data_re.match(line):
            continue
        line = re.sub(r'\s+', ' ', line.strip())
        if line:
            cleaned.append(line)
    return '\n'.join(cleaned)


def calibration_data_size(payload):
    """Count data points in normalized WERT/axis/text records."""
    count = 0
    for line in payload.splitlines():
        parts = line.split(None, 1)
        if len(parts) < 2:
            continue
        data = parts[1].strip()
        quoted = re.findall(r'"((?:\\.|[^"\\])*)"', data)
        count += len(quoted) if quoted else len(data.split())
    return count


def compare_calibrations(path_a, path_b):
    """Compare only DSM-related labels and report values plus concise change/size details."""
    all_a = extract_all_comparison_blocks(path_a)
    all_b = extract_all_comparison_blocks(path_b)
    a = {name.upper(): item for name, item in all_a.items() if DSM_SCOPE_RE.search(name)}
    b = {name.upper(): item for name, item in all_b.items() if DSM_SCOPE_RE.search(name)}
    names_a = {name.upper(): name for name in all_a}
    names_b = {name.upper(): name for name in all_b}
    rows = []
    for key in sorted(set(a) | set(b)):
        left, right = a.get(key), b.get(key)
        left_value = canonical_block_payload(left['body']) if left else ''
        right_value = canonical_block_payload(right['body']) if right else ''
        name = names_a.get(key) or names_b.get(key)
        if left and right:
            if left_value == right_value:
                change = 'No change'
            else:
                left_size = calibration_data_size(left_value)
                right_size = calibration_data_size(right_value)
                if left_size != right_size:
                    change = f'Value/content and size changed; {left_size} → {right_size} data points'
                else:
                    change = 'Value/content changed'
        elif left:
            change = 'Removed from DCM 2'
        else:
            change = 'Added in DCM 2'
        rows.append({'Calibration': name, 'DCM 1 Value': left_value,
                     'DCM 2 Value': right_value, 'Change': change})
    return rows


def write_comparison_excel(path_a, path_b, rows, output_path):
    if Workbook is None:
        raise RuntimeError('openpyxl is required. Run: py -m pip install openpyxl')
    wb = Workbook()
    ws = wb.active
    ws.title = 'DSM Comparison'
    headers = ['Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change']
    _style_sheet(ws, 'ETAS DCM – DSM Calibration Comparison', headers)
    ws['A2'] = f'DCM 1: {Path(path_a).name}'
    ws['B2'] = f'DCM 2: {Path(path_b).name}'
    for i, row in enumerate(rows, 4):
        for j, key in enumerate(headers, 1):
            cell = ws.cell(i, j, row[key])
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    if rows:
        tab = Table(displayName='DSMCalibrationComparison', ref=f'A3:D{3+len(rows)}')
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(tab)
    ws.freeze_panes = 'A4'
    for col, width in {'A':48, 'B':62, 'C':62, 'D':36}.items():
        ws.column_dimensions[col].width = width
    wb.save(output_path)


def write_comparison_html(path_a, path_b, rows, output_path):
    headers = ['Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change']
    table_rows = []
    for row in rows:
        change = row['Change']
        cells = ''.join(f'<td>{html.escape(str(row[h]))}</td>' for h in headers)
        table_rows.append(f'<tr data-change="{html.escape(change)}">{cells}</tr>')
    doc = f"""<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>ETAS DCM DSM Comparison</title>
<style>
body{{font-family:"Segoe UI",Arial,sans-serif;margin:0;background:#f4f7fa;color:#172b3a}}
header{{background:#1f4e78;color:white;padding:22px 28px}}
main{{padding:22px 28px}} .meta{{color:#dce8f2;font-size:13px;margin-top:7px}}
.cards{{display:flex;gap:12px;flex-wrap:wrap;margin:0 0 18px}}
.card{{background:white;border:1px solid #d7e0e8;border-radius:8px;padding:12px 16px;min-width:150px}}
.card strong{{display:block;font-size:23px;margin-top:5px}}
.controls{{display:flex;gap:10px;justify-content:flex-end;margin:12px 0}}
input,select{{padding:9px;border:1px solid #bdc9d4;border-radius:6px;background:white}}
input{{width:330px;max-width:55vw}}
.wrap{{overflow:auto;max-height:75vh;background:white;border:1px solid #d7e0e8;border-radius:8px}}
table{{border-collapse:collapse;width:100%;min-width:1000px}}
th{{position:sticky;top:0;background:#1f4e78;color:white;text-align:left;z-index:1}}
th,td{{padding:9px 11px;border-bottom:1px solid #e4ebf1;vertical-align:top;font-size:12px;white-space:pre-wrap;overflow-wrap:anywhere}}
tr[data-change="No change"] td{{background:#f4fbf6}}
tr:not([data-change="No change"]) td{{background:#fff8ed}}
</style>
<script>
function filterRows(){{
 const q=document.getElementById('q').value.toLowerCase();
 const status=document.getElementById('status').value;
 document.querySelectorAll('#results tbody tr').forEach(r=>{{
  const textMatch=r.innerText.toLowerCase().includes(q);
  const change=r.dataset.change;
  const statusMatch=!status||(status==='Changed'&&change!=='No change')||(status==='No change'&&change==='No change');
  r.style.display=textMatch&&statusMatch?'':'none';
 }});
}}
</script></head><body>
<header><h1>ETAS DCM – DSM Calibration Comparison</h1>
<div class="meta">DCM 1: {html.escape(Path(path_a).name)} &nbsp; | &nbsp; DCM 2: {html.escape(Path(path_b).name)}</div></header>
<main><div class="cards">
<div class="card">DSM-related labels compared<strong>{len(rows)}</strong></div>
<div class="card">Changed / added / removed<strong>{sum(r['Change']!='No change' for r in rows)}</strong></div>
<div class="card">Unchanged<strong>{sum(r['Change']=='No change' for r in rows)}</strong></div>
</div>
<div class="controls"><input id="q" oninput="filterRows()" placeholder="Search DFC, FID, DINH, DSM label or value...">
<select id="status" onchange="filterRows()"><option value="">All changes</option><option value="Changed">Changed / added / removed</option><option value="No change">No change</option></select></div>
<div class="wrap"><table id="results"><thead><tr>{''.join(f'<th>{h}</th>' for h in headers)}</tr></thead><tbody>{''.join(table_rows)}</tbody></table></div></main></body></html>"""
    Path(output_path).write_text(doc, encoding='utf-8')


def analyze(path):
    path = Path(path)
    text = read_text(path)
    blocks = extract_blocks(text)
    dfc_rows = find_dfc_candidates(blocks)
    config_rows = extract_dfc_configurations(blocks, dfc_rows)
    config_summary_rows = extract_dfc_configuration_summary(blocks, dfc_rows, text)
    dinh_rows = extract_dinh_assessment(text, dfc_rows)
    return {
        'file': str(path),
        'metadata': extract_metadata(text, path),
        'rows': dfc_rows,
        'config_rows': config_rows,
        'config_summary_rows': config_summary_rows,
        'dinh_rows': dinh_rows,
        'block_count': len(blocks),
        'analyzed_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    }


def autosize(ws, max_width=55):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            max_len = max(max_len, len('' if cell.value is None else str(cell.value)))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 10), max_width)


def _style_sheet(ws, title, headers):
    title_fill = PatternFill('solid', fgColor='1F4E78')
    header_fill = PatternFill('solid', fgColor='5B9BD5')
    ws['A1'] = title
    ws['A1'].font = Font(bold=True, size=16, color='FFFFFF')
    ws['A1'].fill = title_fill
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for c, h in enumerate(headers, 1):
        cell = ws.cell(3, c, h)
        cell.fill = header_fill
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def write_excel(result, output_path):
    if Workbook is None:
        raise RuntimeError('openpyxl is required. Run: py -m pip install openpyxl')

    wb = Workbook()
    info = wb.active
    info.title = 'DCM Information'

    meta_headers = ['Field', 'Value']
    _style_sheet(info, 'ETAS DCM – DCM Information', meta_headers)
    rr = 4
    for k, v in result['metadata'].items():
        info.cell(rr, 1, k)
        info.cell(rr, 2, v)
        rr += 1
    info.cell(rr + 1, 1, 'Analysis statistics').font = Font(bold=True)
    stats = [
        ('Total DFCs', len(result['rows'])),
        ('Total DFC-linked parameters', len(result['config_rows'])),
        ('Unique DFC-linked parameters', len({x['Parameter'].upper() for x in result['config_rows']})),
        ('FESTWERT blocks scanned', result['block_count']),
        ('Analyzed at', result['analyzed_at']),
    ]
    for i, (k, v) in enumerate(stats, rr + 2):
        info.cell(i, 1, k)
        info.cell(i, 2, v)
    info.freeze_panes = 'A4'
    autosize(info)

    overview = wb.create_sheet('DFC Overview')
    overview_headers = ['DFC', 'Description', 'DTCO (DFES_DTCO.DFC_xxx_C)', 'FTB (DFES_FaultTyp.DFC_xxx_C)', '3-Byte PCode']
    _style_sheet(overview, 'ETAS DCM – DFC Overview', overview_headers)
    for i, row in enumerate(result['rows'], 4):
        overview.cell(i, 1, f"DFC_{row['DFC']}")
        overview.cell(i, 2, row['Description'])
        overview.cell(i, 3, row['DTCO_Hex'])
        overview.cell(i, 4, row['FaultType_Hex'])
        overview.cell(i, 5, row['PCode_3Byte'])
    if result['rows']:
        tab = Table(displayName='DFC_Overview', ref=f'A3:E{3 + len(result["rows"])}')
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        overview.add_table(tab)
    overview.freeze_panes = 'A4'
    autosize(overview)
    overview.column_dimensions['B'].width = 55

    config = wb.create_sheet('DFC Configuration')
    config_headers = ['DFC', 'Control Mask DFC_CtlMsk.DFC_xxx_C', 'Disable Mask DFC_DisblMsk.DFC_xxx_C', 'Fault Class Mask DFES_Cls.DFC_xxx_C', 'Static Priority and Tester Visibility Class']
    _style_sheet(config, 'ETAS DCM – DFC Configuration', config_headers)
    for i, row in enumerate(result['config_summary_rows'], 4):
        vals = [row['DFC'], row['Control Mask'], row['Disable Mask'], row['DFC Class'], row['Static Priority and Tester Visibility Class']]
        for c, v in enumerate(vals, 1):
            config.cell(i, c, v)
    if result['config_summary_rows']:
        tab = Table(displayName='DFC_Configuration', ref=f'A3:E{3 + len(result["config_summary_rows"])}')
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        config.add_table(tab)
    config.freeze_panes = 'A4'
    autosize(config)
    config.column_dimensions['A'].width = 24
    config.column_dimensions['B'].width = 34
    config.column_dimensions['C'].width = 38
    config.column_dimensions['D'].width = 38
    config.column_dimensions['E'].width = 48

    dinh = wb.create_sheet('DINH Assessment')
    dinh_headers = ['DFC', 'Inhibitable FID / Inhibit Limit Condition', 'FID Count']
    _style_sheet(dinh, 'ETAS DCM – DINH Assessment', dinh_headers)
    for i, row in enumerate(result['dinh_rows'], 4):
        dinh.cell(i, 1, row['DFC'])
        dinh.cell(i, 2, row['Inhibitable FIDs and Limit Conditions'])
        dinh.cell(i, 3, row['FID Count'])
    if result['dinh_rows']:
        tab = Table(displayName='DINH_Assessment', ref=f'A3:C{3 + len(result["dinh_rows"])}')
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        dinh.add_table(tab)
    dinh.freeze_panes = 'A4'
    autosize(dinh)
    dinh.column_dimensions['A'].width = 24
    dinh.column_dimensions['B'].width = 62
    dinh.column_dimensions['C'].width = 14
    for row_idx in range(4, 4 + len(result['dinh_rows'])):
        dinh.cell(row_idx, 2).alignment = Alignment(
            vertical='top', horizontal='left', wrap_text=True
        )
        pair_count = result['dinh_rows'][row_idx - 4]['FID Count']
        dinh.row_dimensions[row_idx].height = max(18, min(240, 18 * max(1, pair_count)))

    wb.save(output_path)


def html_table(headers, rows, table_id=''):
    tid = f' id="{html.escape(table_id)}"' if table_id else ''
    out = [f'<table{tid}><thead><tr>']
    out.extend(f'<th>{html.escape(str(h))}</th>' for h in headers)
    out.append('</tr></thead><tbody>')
    for row in rows:
        cells = []
        for idx, x in enumerate(row):
            cls = ' class="dinh-pairs"' if table_id == 'dinhTbl' and idx == 1 else ''
            cells.append(f'<td{cls}>{html.escape(str(x if x is not None else ""))}</td>')
        out.append('<tr>' + ''.join(cells) + '</tr>')
    out.append('</tbody></table>')
    return '\n'.join(out)


def write_html(result, output_path):
    info_rows = list(result['metadata'].items())
    overview_rows = [
        [f'DFC_{x["DFC"]}', x['Description'], x['DTCO_Hex'], x['FaultType_Hex'], x['PCode_3Byte']]
        for x in result['rows']
    ]
    config_rows = [
        [x['DFC'], x['Control Mask'], x['Disable Mask'], x['DFC Class'], x['Static Priority and Tester Visibility Class']]
        for x in result['config_summary_rows']
    ]
    dinh_rows = [
        [x['DFC'], x['Inhibitable FIDs and Limit Conditions'], x['FID Count']]
        for x in result['dinh_rows']
    ]
    dtco_values = {x['DTCO_Hex'] for x in result['rows'] if x['DTCO_Hex'] and x['DTCO_Hex'] != '0x0000'}
    pcode_values = {x['PCode_3Byte'] for x in result['rows'] if x['PCode_3Byte']}
    missing_pcodes = sum(1 for x in result['rows'] if x['PCode_3Byte'] == '0x000000')

    stats = [
        ('Total DFCs', len(result['rows'])),
        ('DFC-linked parameters', len(result['config_rows'])),
        ('FESTWERT blocks scanned', result['block_count']),
        ('Unique DTCO', len(dtco_values)),
        ('Unique P-Codes', len(pcode_values)),
        ('Missing P-Codes', missing_pcodes),
    ]

    doc = f'''<!doctype html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ETAS DCM DFC Analyzer</title>
<style>
:root {{--navy:#173F67;--navy2:#1F4E78;--bg:#F4F7FA;--text:#172B3A;--muted:#66788A;--border:#D7E0E8}}
* {{box-sizing:border-box}}
html,body {{height:100%;margin:0}}
body {{font-family:"Segoe UI",Arial,sans-serif;background:var(--bg);color:var(--text);overflow:hidden}}
.app {{display:flex;height:100vh;min-height:640px}}
.sidebar {{width:245px;background:var(--navy);color:#fff;display:flex;flex-direction:column;padding:22px 14px 16px;flex-shrink:0}}
.brand {{padding:4px 12px 24px;border-bottom:1px solid rgba(255,255,255,.16);margin-bottom:18px}}
.brand-title {{font-size:18px;font-weight:700}}
.brand-sub {{font-size:12px;opacity:.72;margin-top:5px}}
.nav-title {{padding:0 12px 8px;font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:.62}}
.nav {{display:flex;flex-direction:column;gap:7px}}
.nav button {{width:100%;border:0;border-radius:8px;background:transparent;color:#fff;text-align:left;padding:12px 13px;font-size:14px;cursor:pointer}}
.nav button:hover {{background:rgba(255,255,255,.10)}}
.nav button.active {{background:#fff;color:var(--navy);font-weight:600;box-shadow:0 2px 7px rgba(0,0,0,.10)}}
.sidebar-footer {{margin-top:auto;padding:12px;font-size:11px;line-height:1.5;opacity:.65}}
.main {{flex:1;overflow:auto}}
.topbar {{background:#fff;border-bottom:1px solid var(--border);padding:18px 28px;position:sticky;top:0;z-index:5}}
.topbar-title {{font-size:13px;color:var(--muted)}}
.content {{padding:26px 30px 32px}}
.page {{display:none}}
.page.active {{display:block}}
h1 {{margin:0;font-size:30px;color:#193A5A;letter-spacing:-.3px}}
.page-subtitle {{color:var(--muted);font-size:13px;margin-top:7px}}
.cards {{display:grid;grid-template-columns:repeat(3,minmax(180px,1fr));gap:15px;margin:24px 0 22px;max-width:1050px}}
.card {{background:#fff;border:1px solid var(--border);border-radius:10px;padding:17px 18px}}
.card-label {{font-size:13px;color:#415465}}
.card-value {{display:block;margin-top:6px;font-size:26px;font-weight:700;color:#173F67}}
.section-card {{background:#fff;border:1px solid var(--border);border-radius:10px;padding:18px;margin-top:18px}}
.section-title {{font-size:16px;font-weight:650;margin-bottom:12px}}
.meta-grid {{display:grid;grid-template-columns:minmax(160px,240px) 1fr;border-top:1px solid var(--border)}}
.meta-grid div {{padding:10px 8px;border-bottom:1px solid var(--border);font-size:13px}}
.meta-key {{color:#4E6172;font-weight:600}}
.meta-value {{color:#1E2F3E}}
.search-row {{display:flex;justify-content:flex-end;margin-bottom:10px}}
.search {{width:360px;max-width:100%;padding:9px 11px;border:1px solid #BCC9D4;border-radius:7px;outline:none;font-size:13px}}
.search:focus {{border-color:#6D9BC1;box-shadow:0 0 0 3px rgba(47,111,163,.10)}}
.tablewrap {{background:#fff;border:1px solid var(--border);border-radius:10px;overflow:auto;max-height:calc(100vh - 220px)}}
table {{border-collapse:collapse;width:100%;min-width:800px;background:#fff}}
th,td {{padding:9px 11px;border-bottom:1px solid #E7EDF2;text-align:left;vertical-align:top;font-size:12px}}
th {{position:sticky;top:0;background:var(--navy2);color:#fff;z-index:2;font-size:12px;font-weight:600}}
tr:hover td {{background:#F7FAFC}}
.small {{color:var(--muted);font-size:12px}}\n.dinh-pairs {{white-space:pre-line;line-height:1.65;min-width:650px}}
.info-note {{display:inline-block;margin-top:10px;padding:7px 10px;background:#EAF2F8;border:1px solid #C9DCEB;border-radius:6px;color:#315B7B;font-size:12px}}
@media (max-width:900px) {{.sidebar {{width:205px}} .cards {{grid-template-columns:1fr}}}}
</style>
<script>
function showView(id,button){{
 document.querySelectorAll('.page').forEach(v=>v.classList.remove('active'));
 document.getElementById(id).classList.add('active');
 document.querySelectorAll('.nav button').forEach(v=>v.classList.remove('active'));
 button.classList.add('active');
 const t={{info:'DCM Information',overview:'DFC Overview',config:'DFC Configuration'}};
 document.getElementById('topbarTitle').textContent=t[id];
}}
function filterTable(id,value){{
 const root=document.getElementById(id); const rows=root.querySelectorAll('tbody tr');
 value=value.toLowerCase();
 rows.forEach(r=>r.style.display=r.innerText.toLowerCase().includes(value)?'':'none');
}}
</script>
</head>
<body>
<div class="app">
<aside class="sidebar">
 <div class="brand"><div class="brand-title">ETAS DCM Analyzer</div><div class="brand-sub">Assessment &amp; calibration analysis</div></div>
 <div class="nav-title">Navigation</div>
 <nav class="nav">
  <button class="active" onclick="showView('info',this)">DCM Information</button>
  <button onclick="showView('overview',this)">DFC Overview</button>
  <button onclick="showView('config',this)">DFC Configuration</button>
  <button onclick="showView('dinh',this)">DINH Assessment</button>
 </nav>
 <div class="sidebar-footer">Input: {html.escape(result['metadata'].get('Input file',''))}<br>Generated: {html.escape(result['analyzed_at'])}</div>
</aside>
<main class="main">
 <div class="topbar"><div class="topbar-title" id="topbarTitle">DCM Information</div></div>
 <div class="content">
  <section id="info" class="page active">
   <h1>ETAS DCM – DCM Information</h1>
   <div class="page-subtitle">Overview of the input DCM and analysis scope</div>
   <div class="cards">{''.join(f'<div class="card"><span class="card-label">{html.escape(k)}</span><span class="card-value">{html.escape(str(v))}</span></div>' for k,v in stats)}</div>
   <div class="section-card"><div class="section-title">DCM Details</div><div class="meta-grid">{''.join(f'<div class="meta-key">{html.escape(str(k))}</div><div class="meta-value">{html.escape(str(v))}</div>' for k,v in info_rows)}</div></div>
  </section>
  <section id="overview" class="page">
   <h1>DFC Overview</h1>
   <div class="page-subtitle">DFC / DEM event identification and 3-byte PCode mapping</div>
   <div class="section-card"><div class="search-row"><input class="search" onkeyup="filterTable('ov',this.value)" placeholder="Search DFC, description or PCode..."></div><div class="tablewrap">
   {html_table(['DFC','Description','DTCO (DFES_DTCO.DFC_xxx_C)','FTB (DFES_FaultTyp.DFC_xxx_C)','3-Byte PCode'],overview_rows,'ov')}</div></div>
  </section>
  <section id="config" class="page">
   <h1>DFC Configuration</h1>
   <div class="page-subtitle">DFC control, disable, fault class and tester visibility configuration</div>
   <div class="info-note">{len(config_rows):,} DFC configuration records evaluated.</div>
   <div class="section-card"><div class="search-row"><input class="search" onkeyup="filterTable('cfg',this.value)" placeholder="Search DFC, parameter, group, value..."></div><div class="tablewrap">
   {html_table(['DFC','Control Mask DFC_CtlMsk.DFC_xxx_C','Disable Mask DFC_DisblMsk.DFC_xxx_C','Fault Class Mask DFES_Cls.DFC_xxx_C','Static Priority and Tester Visibility Class'],config_rows,'cfg')}</div></div>
  </section>
  <section id="dinh" class="page">
   <h1>DINH Assessment</h1>
   <div class="page-subtitle">Inhibitable FIDs and their corresponding inhibit limit conditions for each DFC</div>
   <div class="info-note">{len(dinh_rows):,} DFC/FID/limit records found.</div>
   <div class="section-card">
    <div class="search-row"><input class="search" onkeyup="filterTable('dinhTbl',this.value)" placeholder="Search DFC, FID or inhibit limit condition..."></div>
    <div class="tablewrap">
    {html_table(['DFC','Inhibitable FID / Inhibit Limit Condition','FID Count'],dinh_rows,'dinhTbl')}
    </div>
   </div>
  </section>
 </div>
</main>
</div>
</body>
</html>'''
    Path(output_path).write_text(doc, encoding='utf-8')


def run_gui():
    if tk is None:
        print('Tkinter is not available.')
        return

    root = tk.Tk()
    root.title('ETAS DCM – DFC Analyzer')
    root.geometry('1050x700')
    root.minsize(850, 550)

    input_var = tk.StringVar()
    output_var = tk.StringVar()
    compare_var = tk.StringVar()
    result_holder = {'result': None}

    top = ttk.Frame(root, padding=15)
    top.pack(fill='x')
    ttk.Label(top, text='ETAS DCM – DFC Analyzer', font=('Segoe UI', 16, 'bold')).grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 10))
    ttk.Label(top, text='Input DCM:').grid(row=1, column=0, sticky='w')
    ttk.Entry(top, textvariable=input_var).grid(row=1, column=1, sticky='ew', padx=8)
    ttk.Button(top, text='Browse', command=lambda: choose_input()).grid(row=1, column=2)
    ttk.Label(top, text='Additional DCM (optional):').grid(row=2, column=0, sticky='w', pady=(8, 0))
    ttk.Entry(top, textvariable=compare_var).grid(row=2, column=1, sticky='ew', padx=8, pady=(8, 0))
    ttk.Button(top, text='Browse', command=lambda: choose_compare()).grid(row=2, column=2, pady=(8, 0))
    ttk.Label(top, text='Output folder:').grid(row=3, column=0, sticky='w', pady=(8, 0))
    ttk.Entry(top, textvariable=output_var).grid(row=3, column=1, sticky='ew', padx=8, pady=(8, 0))
    ttk.Button(top, text='Browse', command=lambda: choose_output()).grid(row=3, column=2, pady=(8, 0))
    top.columnconfigure(1, weight=1)

    action = ttk.Frame(root, padding=(15, 0, 15, 10))
    action.pack(fill='x')

    notebook = ttk.Notebook(root)
    notebook.pack(fill='both', expand=True, padx=15, pady=(0, 15))
    info_frame = ttk.Frame(notebook)
    overview_frame = ttk.Frame(notebook)
    notebook.add(info_frame, text='DCM Information')
    notebook.add(overview_frame, text='DFC Overview')

    def choose_input():
        p = filedialog.askopenfilename(title='Select DCM file', filetypes=[('DCM files', '*.dcm *.DCM'), ('All files', '*.*')])
        if p:
            input_var.set(p)
            if not output_var.get():
                output_var.set(str(Path(p).parent / 'Output'))

    def choose_compare():
        p = filedialog.askopenfilename(title='Select additional DCM for comparison', filetypes=[('DCM files', '*.dcm *.DCM'), ('All files', '*.*')])
        if p:
            compare_var.set(p)

    def choose_output():
        p = filedialog.askdirectory(title='Select output folder')
        if p:
            output_var.set(p)

    def clear_frame(frame):
        for widget in frame.winfo_children():
            widget.destroy()

    def populate_info(result):
        clear_frame(info_frame)
        t = tk.Text(info_frame, wrap='none', font=('Consolas', 10))
        t.pack(fill='both', expand=True, padx=10, pady=10)
        t.insert('end', 'DCM INFORMATION\n' + '=' * 80 + '\n\n')
        for k, v in result['metadata'].items():
            t.insert('end', f'{k}: {v}\n')
        t.insert('end', '\nANALYSIS STATISTICS\n' + '=' * 80 + '\n')
        t.insert('end', f"Total DFCs: {len(result['rows'])}\n")
        t.insert('end', f"DFC-linked parameters: {len(result['config_rows'])}\n")
        t.insert('end', f"FESTWERT blocks scanned: {result['block_count']}\n")
        t.configure(state='disabled')

    def populate_overview(result):
        clear_frame(overview_frame)
        f = ttk.Frame(overview_frame)
        f.pack(fill='both', expand=True, padx=10, pady=10)
        cols = ('DFC', 'Description', 'DTCO', 'FTB', 'PCode')
        tree = ttk.Treeview(f, columns=cols, show='headings')
        widths = {'DFC':180, 'Description':500, 'DTCO':180, 'FTB':180, 'PCode':180}
        headings = {'DFC':'DFC', 'Description':'Description', 'DTCO':'DTCO (DFES_DTCO.DFC_xxx_C)', 'FTB':'FTB (DFES_FaultTyp.DFC_xxx_C)', 'PCode':'3-Byte PCode'}
        for c in cols:
            tree.heading(c, text=headings[c])
            tree.column(c, width=widths[c], anchor='w')
        vs = ttk.Scrollbar(f, orient='vertical', command=tree.yview)
        hs = ttk.Scrollbar(f, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vs.grid(row=0, column=1, sticky='ns')
        hs.grid(row=1, column=0, sticky='ew')
        f.rowconfigure(0, weight=1); f.columnconfigure(0, weight=1)
        for r in result['rows']:
            tree.insert('', 'end', values=(f"DFC_{r['DFC']}", r['Description'], r['DTCO_Hex'], r['FaultType_Hex'], r['PCode_3Byte']))

    def open_dinh_window():
        result = result_holder['result']
        if not result:
            messagebox.showwarning('Analyze first', 'Please analyze a DCM file first.')
            return
        win = tk.Toplevel(root)
        win.title('DINH Assessment')
        win.geometry('1200x750')
        win.minsize(900, 550)
        topf = ttk.Frame(win, padding=10); topf.pack(fill='x')
        ttk.Label(topf, text=f"DINH assessment records: {len(result['dinh_rows'])}", font=('Segoe UI', 11, 'bold')).pack(side='left')
        search = tk.StringVar()
        ttk.Entry(topf, textvariable=search, width=45).pack(side='right')
        ttk.Label(topf, text='Filter:').pack(side='right', padx=(0, 6))
        f = ttk.Frame(win, padding=(10,0,10,10)); f.pack(fill='both', expand=True)
        cols = ('DFC','PAIRS','COUNT')
        tree = ttk.Treeview(f, columns=cols, show='headings')
        heads = {'DFC':'DFC','PAIRS':'Inhibitable FID / Inhibit Limit Condition','COUNT':'FID Count'}
        widths = {'DFC':180,'PAIRS':800,'COUNT':100}
        for c in cols:
            tree.heading(c, text=heads[c]); tree.column(c, width=widths[c], anchor='w')
        vs=ttk.Scrollbar(f,orient='vertical',command=tree.yview); hs=ttk.Scrollbar(f,orient='horizontal',command=tree.xview)
        tree.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        tree.grid(row=0,column=0,sticky='nsew'); vs.grid(row=0,column=1,sticky='ns'); hs.grid(row=1,column=0,sticky='ew')
        f.rowconfigure(0,weight=1); f.columnconfigure(0,weight=1)
        def refresh(*_):
            q=search.get().lower()
            for item in tree.get_children(): tree.delete(item)
            for r in result['dinh_rows']:
                vals=(r['DFC'],r['Inhibitable FIDs and Limit Conditions'],r['FID Count'])
                if not q or q in ' | '.join(map(str,vals)).lower():
                    tree.insert('', 'end', values=vals)
        search.trace_add('write', refresh); refresh()

    def open_config_window():
        result = result_holder['result']
        if not result:
            messagebox.showwarning('Analyze first', 'Please analyze a DCM file first.')
            return
        win = tk.Toplevel(root)
        win.title('DFC Configuration – Dynamic DFC Parameter Extraction')
        win.geometry('1250x750')
        win.minsize(900, 550)

        topf = ttk.Frame(win, padding=10); topf.pack(fill='x')
        ttk.Label(topf, text=f"DFC configuration records: {len(result['config_summary_rows'])}", font=('Segoe UI', 11, 'bold')).pack(side='left')
        search = tk.StringVar()
        ttk.Entry(topf, textvariable=search, width=45).pack(side='right')
        ttk.Label(topf, text='Filter:').pack(side='right', padx=(0, 6))

        f = ttk.Frame(win, padding=(10, 0, 10, 10)); f.pack(fill='both', expand=True)
        cols = ('DFC','Control Mask','Disable Mask','DFC Class','Static Priority and Tester Visibility Class')
        tree = ttk.Treeview(f, columns=cols, show='headings')
        headings = {
            'DFC':'DFC',
            'Control Mask':'Control Mask DFC_CtlMsk.DFC_xxx_C',
            'Disable Mask':'Disable Mask DFC_DisblMsk.DFC_xxx_C',
            'DFC Class':'Fault Class Mask DFES_Cls.DFC_xxx_C',
            'Static Priority and Tester Visibility Class':'Static Priority and Tester Visibility Class'
        }
        widths = {'DFC':180,'Control Mask':300,'Disable Mask':340,'DFC Class':330,'Static Priority and Tester Visibility Class':430}
        for c in cols:
            tree.heading(c, text=headings[c])
            tree.column(c, width=widths[c], anchor='w')
        vs=ttk.Scrollbar(f,orient='vertical',command=tree.yview); hs=ttk.Scrollbar(f,orient='horizontal',command=tree.xview)
        tree.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        tree.grid(row=0,column=0,sticky='nsew'); vs.grid(row=0,column=1,sticky='ns'); hs.grid(row=1,column=0,sticky='ew')
        f.rowconfigure(0,weight=1); f.columnconfigure(0,weight=1)

        def refresh(*_):
            q=search.get().lower()
            for item in tree.get_children(): tree.delete(item)
            for r in result['config_summary_rows']:
                vals=(r['DFC'],r['Control Mask'],r['Disable Mask'],r['DFC Class'],r['Static Priority and Tester Visibility Class'])
                if not q or q in ' | '.join(str(v) for v in vals).lower(): tree.insert('', 'end', values=vals)
        search.trace_add('write', refresh)
        refresh()

    ttk.Button(action, text='Analyze DCM', command=lambda: analyze_click()).pack(side='left')
    ttk.Button(action, text='Open DFC Configuration', command=open_config_window).pack(side='left', padx=8)
    ttk.Button(action, text='Open DINH Assessment', command=open_dinh_window).pack(side='left', padx=8)
    ttk.Button(action, text='Exit', command=root.destroy).pack(side='right')

    def analyze_click():
        try:
            if not input_var.get():
                messagebox.showwarning('Input required', 'Select a DCM file first.'); return
            inp = Path(input_var.get())
            if not inp.exists():
                messagebox.showerror('File not found', str(inp)); return
            outdir = Path(output_var.get()) if output_var.get().strip() else (inp.parent / 'Output')
            outdir.mkdir(parents=True, exist_ok=True)
            if compare_var.get().strip():
                other = Path(compare_var.get().strip())
                if not other.exists():
                    messagebox.showerror('File not found', str(other)); return
                rows = compare_calibrations(inp, other)
                base = inp.stem + '_vs_' + other.stem + '_Calibration_Comparison'
                xlsx, html_path = outdir / f'{base}.xlsx', outdir / f'{base}.html'
                write_comparison_excel(inp, other, rows, xlsx)
                write_comparison_html(inp, other, rows, html_path)
                messagebox.showinfo('Comparison completed', f"Total labels: {len(rows)}\nSame: {sum(r['Change']=='No change' for r in rows)}\nDifferent: {sum(r['Change'] not in ('No change','Removed from DCM 2','Added in DCM 2') for r in rows)}\nOnly in DCM 1: {sum(r['Change']=='Removed from DCM 2' for r in rows)}\nOnly in DCM 2: {sum(r['Change']=='Added in DCM 2' for r in rows)}\n\nExcel: {xlsx}\nHTML: {html_path}")
                return
            result = analyze(inp)
            result_holder['result'] = result
            populate_info(result); populate_overview(result)
            base = inp.stem + '_DFC_Analysis'
            write_excel(result, outdir / f'{base}.xlsx')
            write_html(result, outdir / f'{base}.html')
            messagebox.showinfo('Completed', f"Analysis completed.\n\nDFCs: {len(result['rows'])}\nDFC-linked parameters: {len(result['config_rows'])}\n\nExcel: {outdir / (base + '.xlsx')}\nHTML: {outdir / (base + '.html')}")
        except Exception as e:
            messagebox.showerror('Error', str(e))

    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description='Analyze ETAS DCM DFC/PCode and DFC-linked calibration/configuration data.')
    parser.add_argument('input', nargs='?', help='Input DCM file')
    parser.add_argument('--compare', help='Optional second DCM file; generates calibration comparison only')
    parser.add_argument('--outdir', help='Output directory')
    args = parser.parse_args()
    if not args.input:
        run_gui(); return
    inp=Path(args.input)
    outdir=Path(args.outdir) if args.outdir else (inp.parent / 'Output')
    outdir.mkdir(parents=True, exist_ok=True)
    if args.compare:
        other=Path(args.compare)
        if not other.exists():
            parser.error(f'Comparison DCM not found: {other}')
        rows=compare_calibrations(inp, other)
        base=inp.stem+'_vs_'+other.stem+'_Calibration_Comparison'
        write_comparison_excel(inp, other, rows, outdir/f'{base}.xlsx')
        write_comparison_html(inp, other, rows, outdir/f'{base}.html')
        print(f'Created: {outdir/(base+".xlsx")}')
        print(f'Created: {outdir/(base+".html")}')
        print(f'Total labels: {len(rows)}')
        for status in ('No change','Value/content changed','Removed from DCM 2','Added in DCM 2'):
            print(f"{status}: {sum(row['Change'] == status for row in rows)}")
        return
    result=analyze(inp)
    base=inp.stem+'_DFC_Analysis'
    write_excel(result, outdir/f'{base}.xlsx')
    write_html(result, outdir/f'{base}.html')
    print(f'Created: {outdir/(base+".xlsx")}')
    print(f'Created: {outdir/(base+".html")}')
    print(f'DFCs: {len(result["rows"])}')
    print(f'DFC-linked parameters: {len(result["config_rows"])}')


if __name__ == '__main__':
    main()
