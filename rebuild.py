#!/usr/bin/env python3
"""
Reads the xlsx source files and regenerates index.html with fresh data.
Run directly: uv run --with openpyxl python3 -I rebuild.py
"""
import os, sys
from datetime import datetime
from collections import Counter

BASE     = os.path.dirname(os.path.abspath(__file__))
DELTA    = os.path.join(BASE, 'TERNIUM - Delta Consolidado.xlsx')
PL_FILE  = os.path.join(BASE, 'TERNIUM - Parking Lots Consolidado.xlsx')
MC_FILE  = os.path.join(BASE, 'Situación Actual Material Cluster.xlsx')
SOW_FILE = os.path.join(BASE, 'Puntos SOW SAP v2.xlsx')
OUT      = os.path.join(BASE, 'index.html')

try:
    import openpyxl
except ImportError:
    sys.exit('openpyxl not found. Run: pip install openpyxl')

# ── safe encoding for JS single-quoted strings ────────────────────────────────
def s(v, maxlen=None):
    if v is None:
        return ''
    t = str(v).strip().replace('\n', ' ').replace('\r', '')
    t = t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    t = t.replace("'", '&#39;').replace('"', '&quot;')
    if maxlen:
        t = t[:maxlen]
    return t

def pct(n, d):
    return f'{n/d*100:.1f}' if d else '0'

def bpct(n, d):
    return f'{min(n/d*100, 100):.1f}' if d else '0'

# ── DELTAS ────────────────────────────────────────────────────────────────────
wb_d  = openpyxl.load_workbook(DELTA, data_only=True)
ws_d  = wb_d['GAP List']
rows_d = [r for r in ws_d.iter_rows(min_row=5, values_only=True) if any(c is not None for c in r)]

total_d   = len(rows_d)
stat_d    = Counter(r[9]  for r in rows_d if r[9])
prio_d    = Counter(r[7]  for r in rows_d if r[7])
type_d    = Counter(r[12] for r in rows_d if r[12])
mod_d     = Counter(r[1]  for r in rows_d if r[1])

open_d    = stat_d.get('Creado', 0)
closed_d  = stat_d.get('Cerrado', 0)
aprov_d   = stat_d.get('Aprobado', 0)
cancel_d  = sum(v for k,v in stat_d.items() if 'Cancelado' in str(k))
reject_d  = stat_d.get('Rechazado', 0)
mand_d    = prio_d.get('1 - Obligatorio', 0)
iface_d   = sum(v for k,v in type_d.items() if 'Interfaz' in str(k))
enh_d     = sum(v for k,v in type_d.items() if 'nhace' in str(k))
newcfg_d  = sum(v for k,v in type_d.items() if 'Nueva' in str(k))
rep_d     = sum(v for k,v in type_d.items() if 'Reporte' in str(k))
mig_d     = type_d.get('Conversion/Migración', 0)
other_d   = sum(v for k,v in type_d.items() if k not in ('', None) and not any(x in str(k) for x in ('nhace','Interfaz','Nueva','Reporte','Migra','Conver')))

open_rows_d = [r for r in rows_d if str(r[9] or '').strip() == 'Creado']
mand_open_d = sum(1 for r in rows_d if str(r[7] or '').startswith('1') and str(r[9] or '').strip() == 'Creado')

# ── PARKING LOTS ──────────────────────────────────────────────────────────────
wb_p  = openpyxl.load_workbook(PL_FILE, data_only=True)
ws_p  = wb_p['Parking Lots']
rows_p = [r for r in ws_p.iter_rows(min_row=5, values_only=True) if any(c is not None for c in r)]

total_p      = len(rows_p)
stat_p       = Counter(r[10] for r in rows_p if r[10])
mod_p        = Counter(r[1]  for r in rows_p if r[1])
pl_closed    = sum(v for k, v in stat_p.items() if 'Cerrado' in str(k))
pl_pc        = stat_p.get('Pendiente Cliente', 0)
pl_ps        = stat_p.get('Pendiente SAP', 0)
pl_pending   = pl_pc + pl_ps
pl_clos_pct  = pct(pl_closed, total_p)

def ws_rows(mods):
    return [r for r in rows_p if str(r[1] or '').strip() in mods]

def js_pl_rows(rows):
    lines = []
    for r in rows:
        lines.append(
            "      ['" + s(r[0]) + "','" + s(r[1]) + "','" + s(r[2], 45) +
            "','" + s(r[5], 75) + "','" + s(r[7]) + "','" + s(r[8]) + "','" + s(r[10]) + "']"
        )
    return ',\n'.join(lines)

pp_rows    = ws_rows({'PP', 'AR-PP'})
ba_rows    = ws_rows({'B&A'})
mmim_rows  = ws_rows({'MM-IM', 'AR-MM-IM'})
co_rows    = ws_rows({'CO', 'co', 'AR-CO'})
mmpur_rows = ws_rows({'MM-PUR', 'AR-MM-PUR'})
sd_rows    = ws_rows({'SD', 'AR-SD'})

def ws_delta_bar(mods):
    """Return (open_flex, closed_flex, other_flex) as integer proportions for mini-bar."""
    total  = sum(1 for r in rows_d if str(r[1] or '').strip() in mods)
    open_  = sum(1 for r in rows_d if str(r[1] or '').strip() in mods and str(r[9] or '').strip() == 'Creado')
    closed = sum(1 for r in rows_d if str(r[1] or '').strip() in mods and str(r[9] or '').strip() == 'Cerrado')
    other  = total - open_ - closed
    return open_, closed, other

pp_bar    = ws_delta_bar({'PP', 'AR-PP'})
ba_bar    = ws_delta_bar({'B&A'})
mmim_bar  = ws_delta_bar({'MM-IM', 'AR-MM-IM'})
co_bar    = ws_delta_bar({'CO', 'co', 'AR-CO', 'B&A + CO'})
mmpur_bar = ws_delta_bar({'MM-PUR', 'AR-MM-PUR'})
sd_bar    = ws_delta_bar({'SD', 'AR-SD'})

# ── PROJECT PLAN (SAP Activate phases + milestones) ───────────────────────────
from datetime import date as _date

_today = _date.today()

_phases = [
    ('Preparación', _date(2026, 10, 12), _date(2026, 10, 23),
     'Gobernanza, kickoff, alcance FIN_CO_COGM, acceso sistemas, logística talleres.'),
    ('Exploración',  _date(2026, 10, 26), _date(2026, 11, 20),
     'Talleres Fit-to-Standard BA001–BA110 (BR/AMI), BPD, backlog WRICEF, cierre de deltas.'),
    ('Realización',  _date(2026, 11, 23), _date(2027,  3,  5),
     'Configuración, construcción WRICEF, pruebas unitarias/integración (Ciclo 1+2), UAT, QG3.'),
    ('Despliegue',   _date(2027,  3,  8), _date(2027,  4,  2),
     'Cutover, capacitación usuarios finales, dry run #2, Go-No-Go, Go-Live 4 países.'),
    ('Operación',    _date(2027,  4,  5), _date(2027,  5, 10),
     'Hypercare, resolución incidencias, primer cierre de período, cierre del proyecto.'),
]

_milestones = [
    ('12 Oct 2026', 'Inicio del proyecto (kickoff)',                        'Preparación'),
    ('23 Oct 2026', 'Fin Preparación — estándares del proyecto acordados',  'Preparación'),
    ('20 Nov 2026', 'Fin Exploración — aprobación del diseño',              'Exploración'),
    ('23 Dic 2026', 'Configuración y pruebas unitarias completas',          'Realización'),
    ('05 Mar 2027', 'Aprobación de UAT / QG3 — Quality Gate Realización',  'Realización'),
    ('24 Mar 2027', 'Revisión de preparación Go-Live / Go-No-Go',          'Despliegue'),
    ('02 Abr 2027', 'GO-LIVE — FIN_CO_COGM activado en BR · CO · GT · US', 'Despliegue'),
    ('10 May 2027', 'Transición a soporte / cierre del proyecto',           'Operación'),
]

_milestone_dates = [
    _date(2026, 10, 12), _date(2026, 10, 23), _date(2026, 11, 20),
    _date(2026, 12, 23), _date(2027,  3,  5), _date(2027,  3, 24),
    _date(2027,  4,  2), _date(2027,  5, 10),
]

def _phase_status(start, end):
    if _today < start:   return 'pending'
    if _today >= end:    return 'done'
    return 'active'

def _phase_pct(start, end):
    if _today < start:  return 0
    if _today >= end:   return 100
    return round((_today - start).days / max((end - start).days, 1) * 100)

def _read_mpp_phase_pcts():
    # Phase summary task indices in the .mpp FixedData (202-byte records, % at offset 140)
    _phase_task_nums = {1: 1, 2: 10, 3: 39, 4: 67, 5: 80}
    try:
        import struct as _s
        import olefile as _ole
        _o = _ole.OleFileIO('Project_Plan_FIN_CO_COGM_Activate_BR_AMI_ES-VR02.mpp')
        _fd = _o.openstream(['   114', 'TBkndTask', 'FixedData']).read()
        return {ph: min(_s.unpack_from('<H', _fd, tn * 202 + 140)[0], 100)
                for ph, tn in _phase_task_nums.items()}
    except Exception:
        return {1: 100, 2: 100, 3: 0, 4: 0, 5: 0}

_mpp_pcts = _read_mpp_phase_pcts()

def _clean_task_name(raw):
    # .mpp task names are null-terminated; metadata follows after first \x00
    null_idx = raw.find('\x00')
    if null_idx >= 0:
        raw = raw[:null_idx]
    # Belt-and-suspenders: also stop at first CJK char
    s2 = ''
    for c in raw:
        if ord(c) >= 0x2E80:
            break
        s2 += c
    return s2.strip()

_PHASE_TASK_RANGES  = {1: (1, 9), 2: (10, 37), 3: (38, 114), 4: (115, 129), 5: (130, 135)}
_PHASE_HEADER_TASKS = {1: 1, 2: 10, 3: 38, 4: 115, 5: 130}

def _extract_mpp_incomplete():
    result = {ph: [] for ph in range(1, 6)}
    try:
        import struct as _st
        import olefile as _ol
        _o2 = _ol.OleFileIO('Project_Plan_FIN_CO_COGM_Activate_BR_AMI_ES-VR02.mpp')
        _fd2 = _o2.openstream(['   114', 'TBkndTask', 'FixedData']).read()
        _vd2 = _o2.openstream(['   114', 'TBkndTask', 'Var2Data']).read()
        _vm2 = _o2.openstream(['   114', 'TBkndTask', 'VarMeta']).read()
        HDR = 24; ESZ = 12; NAME_FLD = 188743694; RSZ = 202; PCT_O = 140
        tasks2 = {}
        for i in range((len(_vm2) - HDR) // ESZ):
            off = HDR + i * ESZ
            tnum, voff, fid = _st.unpack_from('<3I', _vm2, off)
            if fid != NAME_FLD or voff + 4 > len(_vd2):
                continue
            slen = _st.unpack_from('<I', _vd2, voff)[0]
            if slen > 400 or voff + 4 + slen * 2 > len(_vd2):
                continue
            raw = _vd2[voff+4:voff+4+slen*2].decode('utf-16-le', errors='replace')
            nm = _clean_task_name(raw)
            if not nm:
                continue
            fo = tnum * RSZ + PCT_O
            p2 = _st.unpack_from('<H', _fd2, fo)[0] if fo + 2 <= len(_fd2) else 0
            tasks2[tnum] = (nm, min(p2, 100))
        for ph, (t_start, t_end) in _PHASE_TASK_RANGES.items():
            hdr_t = _PHASE_HEADER_TASKS[ph]
            for tn in range(t_start, t_end + 1):
                if tn == hdr_t or tn not in tasks2:
                    continue
                nm, p2 = tasks2[tn]
                if p2 < 100:
                    result[ph].append((nm, p2))
    except Exception:
        pass
    return result

_mpp_incomplete = _extract_mpp_incomplete()

_phase_html_parts = []
for _name, _s, _e, _desc in _phases:
    _st  = _phase_status(_s, _e)
    _num = _phases.index((_name, _s, _e, _desc)) + 1
    _mpp_pct = _mpp_pcts.get(_num, 0)
    _delayed  = (_today > _e) and (_mpp_pct < 100)
    _bar_cls = 'fill-green' if _st == 'done' and not _delayed else ('fill-orange' if _delayed else ('fill-gold' if _st == 'active' else 'fill-grey'))
    _pill    = '✓ Complete' if _st == 'done' and not _delayed else ('⚠ Atrasada' if _delayed else ('⚡ In Progress' if _st == 'active' else 'Upcoming'))
    _pill_cls = 'pill-done' if _st == 'done' and not _delayed else ('pill-delayed' if _delayed else ('pill-active' if _st == 'active' else 'pill-pending'))
    _phase_cls = 'done' if _st == 'done' and not _delayed else ('delayed' if _delayed else ('active' if _st == 'active' else 'pending'))
    _date_str = f'{_s.strftime("%-d %b %Y")} → {_e.strftime("%-d %b %Y")}'
    _delay_badge = '<div class="delay-badge">⚠ Delay · Plan: ' + _e.strftime("%-d %b %Y") + '</div>' if _delayed else ''
    _phase_html_parts.append(f'''    <div class="phase {_phase_cls}" onclick="openModal(\'phase-{_num}\')" style="cursor:pointer" title="Click for phase {_num} details">
      <div class="phase-num">{_num}</div><div class="phase-name">{_name}</div>
      <div class="phase-desc">{_desc}</div>
      <div style="font-size:10px;color:var(--sap-grey);margin-bottom:8px;">{_date_str}</div>
      <span class="phase-status-pill {_pill_cls}">{_pill}</span>
      {_delay_badge}
      <div class="phase-progress"><div class="phase-pct">{_mpp_pct}% <span style="font-size:9px;opacity:0.7">MPP</span></div><div class="progress-bar-bg"><div class="progress-bar-fill {_bar_cls}" style="width:{_mpp_pct}%"></div></div></div>
      <div class="kpi-hint" style="margin-top:10px">▸ Click for details</div>
    </div>''')
phases_html = '\n'.join(_phase_html_parts)

_ms_rows_html = ''
for (_dt_str, _label, _phase), _dt in zip(_milestones, _milestone_dates):
    _done = _dt <= _today
    _tag_cls = 'tag-green' if _done else ('tag-orange' if _dt <= _today + __import__('datetime').timedelta(days=14) else 'tag-grey')
    _status_label = '✓ Done' if _done else ('⚡ Upcoming' if _dt <= _today + __import__('datetime').timedelta(days=30) else 'Planned')
    _ms_rows_html += f'''        <tr>
          <td>{_dt_str}</td>
          <td>{_label}</td>
          <td>{_phase}</td>
          <td><span class="tag {_tag_cls}">{_status_label}</span></td>
        </tr>\n'''

# ── SOW SCOPE COMPARISON ──────────────────────────────────────────────────────
wb_sow   = openpyxl.load_workbook(SOW_FILE, data_only=True)
ws_sow   = wb_sow['SOW']
sow_rows = [r for r in ws_sow.iter_rows(min_row=2, values_only=True) if r[0] and r[1]]

ws_add   = wb_sow['Adicionales']
add_rows = [r for r in ws_add.iter_rows(min_row=2, values_only=True) if r[0] and r[2]]

# classification counts
from collections import Counter as _Counter
sow_cls  = _Counter(str(r[4] or '').strip() for r in sow_rows if r[4])
sow_cumplido  = sow_cls.get('Cumplido', 0)
sow_parcial   = sum(v for k, v in sow_cls.items() if 'Parcial' in k)
sow_nocumplido = sum(v for k, v in sow_cls.items() if 'No cumplido' in k)
sow_total     = len(sow_rows)

def _cls_tag(cls):
    c = str(cls or '').strip()
    if 'No cumplido' in c: return 'tag-red', c
    if 'Parcial' in c:     return 'tag-orange', c
    if 'Cumplido' in c:    return 'tag-green', c
    return 'tag-grey', c or '—'

def js_sow_rows():
    lines = []
    for r in sow_rows:
        tag_cls, label = _cls_tag(r[4])
        lines.append(
            "      ['" + s(r[0]) + "','" + s(r[1], 60) + "','" + s(r[2], 60) + "','"
            + s(r[3], 80) + "','" + s(label) + "']"
        )
    return ',\n'.join(lines)

def js_add_rows():
    lines = []
    for r in add_rows:
        lines.append(
            "      ['" + s(r[0]) + "','" + s(r[1]) + "','" + s(r[2], 80) + "','" + s(r[3]) + "']"
        )
    return ',\n'.join(lines)

# ── MATERIAL CLUSTER ──────────────────────────────────────────────────────────
wb_mc  = openpyxl.load_workbook(MC_FILE, data_only=True)
ws_mc  = wb_mc['Sheet1']
mc_rows = [r for r in ws_mc.iter_rows(min_row=2, values_only=True) if r[0] and str(r[0]).strip()]

def js_mc_rows():
    lines = []
    for r in mc_rows:
        cells = [s(r[i] if i < len(r) else '') for i in range(5)]
        lines.append("      ['" + "','".join(cells) + "']")
    return ',\n'.join(lines)

# ── pre-compute CARD_DATA JS blocks ──────────────────────────────────────────
today = datetime.now().strftime('%B %-d, %Y')

# total-deltas rows
td_lines = []
for m, c in sorted(mod_d.items(), key=lambda x: -x[1]):
    op = sum(1 for r in rows_d if str(r[1] or '').strip() == m and str(r[9] or '').strip() == 'Creado')
    top_types = Counter(str(r[12] or '') for r in rows_d if str(r[1] or '').strip() == m)
    top = top_types.most_common(1)[0][0] if top_types else '-'
    td_lines.append(f"      ['{s(m)}','{c}','{op}','{s(top)}']")
total_deltas_js = ',\n'.join(td_lines)

# open-deltas rows
om_lines = []
for r in open_rows_d[:12]:
    om_lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[7])}','{s(r[12])}']")
open_modal_js = ',\n'.join(om_lines)

# closed-deltas rows
cd_lines = []
for m in sorted(mod_d.keys()):
    cnt = sum(1 for r in rows_d if str(r[1] or '').strip() == m and str(r[9] or '').strip() == 'Cerrado')
    if cnt > 0:
        cd_lines.append(f"      ['{s(m)}','{cnt}','Cerrado','Agreed SAP solution']")
closed_modal_js = ',\n'.join(cd_lines)

# mandatory-deltas rows
md_lines = []
for r in rows_d:
    if str(r[7] or '').startswith('1'):
        md_lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[9])}','{s(r[12])}']")
mand_modal_js = ',\n'.join(md_lines)

# total-pl rows
pl_mod_lines = []
for m, c in sorted(mod_p.items(), key=lambda x: -x[1]):
    cl = sum(1 for r in rows_p if str(r[1] or '').strip() == m and 'Cerrado' in str(r[10] or ''))
    pc = sum(1 for r in rows_p if str(r[1] or '').strip() == m and str(r[10] or '') == 'Pendiente Cliente')
    ps = sum(1 for r in rows_p if str(r[1] or '').strip() == m and str(r[10] or '') == 'Pendiente SAP')
    pl_mod_lines.append(f"      ['{s(m)}','{c}','{cl}','{pc}','{ps}']")
total_pl_js = ',\n'.join(pl_mod_lines)

# pl-closed rows
plc_lines = []
for m, c in sorted(mod_p.items(), key=lambda x: -x[1]):
    cl = sum(1 for r in rows_p if str(r[1] or '').strip() == m and 'Cerrado' in str(r[10] or ''))
    if cl > 0:
        plc_lines.append(f"      ['{s(m)}','{cl}','{pct(cl,c)}%','{c}']")
pl_closed_js = ',\n'.join(plc_lines)

# pl-pending rows
pending_by_mod = {}
for r in rows_p:
    m  = str(r[1] or '').strip()
    st = str(r[10] or '').strip()
    if 'Pendiente' in st:
        if m not in pending_by_mod:
            pending_by_mod[m] = {'client': 0, 'sap': 0}
        if st == 'Pendiente Cliente':
            pending_by_mod[m]['client'] += 1
        else:
            pending_by_mod[m]['sap'] += 1

plp_lines = []
for m, v in sorted(pending_by_mod.items(), key=lambda x: -(x[1]['client']+x[1]['sap'])):
    tot = v['client'] + v['sap']
    risk = 'High' if tot >= 10 else ('Medium' if tot >= 3 else 'Low')
    vc = v['client']
    vs = v['sap']
    plp_lines.append(f"      ['{s(m)}','{vc}','{vs}','{tot}','{risk}']")
pl_pending_js = ',\n'.join(plp_lines)

# interfaces rows
iface_lines = []
for r in rows_d:
    t = str(r[12] or '').strip()
    if t in ('Interfaz', 'Enhacement', 'Enhancement'):
        iface_lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[12])}','{s(r[7])}']")
iface_modal_js = ',\n'.join(iface_lines)

# ── bar-drill CARD_DATA: deltas by status ─────────────────────────────────────
def js_delta_rows_for(filter_fn):
    lines = []
    for r in rows_d:
        if filter_fn(r):
            lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[7])}','{s(r[9])}','{s(r[12])}']")
    return ',\n'.join(lines)

BAR_STATUS_KEYS = {
    'Creado':    ('creado',   'Open (Creado)'),
    'Cerrado':   ('cerrado',  'Closed (Cerrado)'),
    'Aprobado':  ('aprobado', 'Approved (Aprobado)'),
    'Rechazado': ('rechazado','Rejected (Rechazado)'),
}
for raw_st, (slug, label) in BAR_STATUS_KEYS.items():
    pass  # built inline in CARD_DATA template

def cancelado_rows_js():
    lines = []
    for r in rows_d:
        if 'Cancelado' in str(r[9] or ''):
            lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[7])}','{s(r[9])}','{s(r[12])}']")
    return ',\n'.join(lines)

def status_rows_js(status_value):
    return js_delta_rows_for(lambda r: str(r[9] or '').strip() == status_value)

# bar-drill: deltas by type
TYPE_GROUPS = [
    ('enh',    'Enhancement',        lambda r: 'nhace' in str(r[12] or '')),
    ('iface',  'Interface',          lambda r: 'Interfaz' in str(r[12] or '')),
    ('newcfg', 'New Configuration',  lambda r: 'Nueva' in str(r[12] or '')),
    ('rep',    'Report',             lambda r: 'Reporte' in str(r[12] or '')),
    ('mig',    'Migration',          lambda r: 'Migra' in str(r[12] or '') or 'Conver' in str(r[12] or '')),
    ('other',  'Other',              lambda r: str(r[12] or '').strip() not in ('', None) and not any(x in str(r[12] or '') for x in ('nhace','Interfaz','Nueva','Reporte','Migra','Conver'))),
]

def type_rows_js(filter_fn):
    lines = []
    for r in rows_d:
        if filter_fn(r):
            lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[9])}','{s(r[12])}']")
    return ',\n'.join(lines)

# bar-drill: deltas by module
def mod_rows_js(module):
    lines = []
    for r in rows_d:
        if str(r[1] or '').strip() == module:
            lines.append(f"      ['{s(r[0])}','{s(r[1])}','{s(r[3],60)}','{s(r[7])}','{s(r[9])}','{s(r[12])}']")
    return ',\n'.join(lines)

# bar-drill: PLs by status
def pl_stat_rows_js(status_value):
    lines = []
    for r in rows_p:
        st = str(r[10] or '').strip()
        match = ('Cerrado' in st) if status_value == '__cerrado__' else (st == status_value)
        if match:
            lines.append(
                "      ['" + s(r[0]) + "','" + s(r[1]) + "','" + s(r[2], 45) +
                "','" + s(r[5], 75) + "','" + s(r[7]) + "','" + s(r[8]) + "','" + s(r[10]) + "']"
            )
    return ',\n'.join(lines)

# bar chart — deltas by module (clickable)
mod_bars_html = ''
for m, c in sorted(mod_d.items(), key=lambda x: -x[1]):
    w   = bpct(c, total_d)
    key = s(m).replace(' ', '_').replace('&amp;', 'AND').replace('&', 'AND')
    mod_bars_html += (
        f'        <div class="bar-row bar-clickable" onclick="openModal(\'bar-mod-{key}\')" title="Click to drill into {s(m)}">'
        f'<span class="bar-label">{s(m)}</span>'
        f'<div class="bar-track"><div class="bar-fill" style="width:{w}%;background:var(--sap-blue);">{c}</div></div>'
        f'<span class="bar-count">{c}</span></div>\n'
    )

# bar chart — PLs by status (clickable)
pl_bars_html = ''
PL_STAT_COLORS = {}
for st, c in sorted(stat_p.items(), key=lambda x: -x[1]):
    w   = bpct(c, total_p)
    col = 'var(--sap-green)' if 'Cerrado' in st else ('var(--sap-red)' if st == 'Pendiente Cliente' else ('var(--sap-orange)' if st == 'Pendiente SAP' else 'var(--sap-grey)'))
    key = s(st).replace(' ', '_').replace('-', '_')
    pl_bars_html += (
        f'        <div class="bar-row bar-clickable" onclick="openModal(\'bar-plstat-{key}\')" title="Click to view {s(st)} items">'
        f'<span class="bar-label">{s(st)}</span>'
        f'<div class="bar-track"><div class="bar-fill" style="width:{w}%;background:{col};">{c}</div></div>'
        f'<span class="bar-count">{c}</span></div>\n'
    )

# open priority table
# open priority table (clickable rows)
open_p12 = [r for r in open_rows_d if str(r[7] or '').startswith(('1', '2'))]
open_rows_html = ''
for r in open_p12:
    ptag = 'tag-red' if str(r[7] or '').startswith('1') else 'tag-gold'
    did  = s(r[0])
    open_rows_html += f'''        <tr class="row-clickable" onclick="openModal('delta-{did}')" title="Click to view full details for {did}">
          <td><strong style="color:var(--sap-blue)">{did}</strong></td>
          <td>{s(r[1])}</td>
          <td>{s(r[3], 60)}</td>
          <td><span class="tag {ptag}">{s(r[7])}</span></td>
          <td>{s(r[12])}</td>
          <td><span class="tag tag-orange">Creado</span></td>
        </tr>\n'''

# pending PLs table (clickable rows)
pending_rows_html = ''
for m, v in sorted(pending_by_mod.items(), key=lambda x: -(x[1]['client']+x[1]['sap'])):
    tot = v['client'] + v['sap']
    tag = 'tag-red' if tot >= 10 else ('tag-orange' if tot >= 3 else 'tag-green')
    imp  = 'Design Impact' if v['client'] >= 5 else 'Config / Other'
    mkey = s(m).replace(' ', '_').replace('&amp;', 'AND').replace('&', 'AND').replace('-', '_')
    pending_rows_html += f'''        <tr class="row-clickable" onclick="openModal('pl-pending-mod-{mkey}')" title="Click to view pending PLs for {m}">
          <td><strong style="color:var(--sap-blue)">{m}</strong></td>
          <td>{v["client"]}</td>
          <td>{v["sap"]}</td>
          <td><span class="tag {tag}">{tot}</span></td>
          <td>{imp}</td>
        </tr>\n'''

# ── delta detail cards (one per open-priority row) ────────────────────────────
def delta_detail_card_js(delta_id):
    """Return JS object literal for a single delta's full detail view."""
    row = next((r for r in rows_d if str(r[0] or '').strip() == delta_id), None)
    if not row:
        return f"{{ title: '{delta_id} — Detail', tableLabel: 'Delta not found', headers: ['Field','Value'], rows: [] }}"
    ptag_js = 'tag-red' if str(row[7] or '').startswith('1') else ('tag-gold' if str(row[7] or '').startswith('2') else 'tag-grey')
    stat_js = str(row[9] or '')
    stat_color = '#BB0000' if stat_js == 'Creado' else ('#107E3E' if stat_js == 'Cerrado' else '#E8A000')
    # Build detail rows as key-value pairs
    fields = [
        ('Delta ID',           s(row[0])),
        ('SAP Module',         s(row[1])),
        ('Priority',           s(row[7])),
        ('Status',             s(row[9])),
        ('Type',               s(row[12])),
        ('Macro Process',      s(row[3])),
        ('Process',            s(row[4])),
        ('Short Description',  s(row[5])),
        ('Detailed Description', s(row[6])),
        ('SAP Alternative',    s(row[15])),
        ('Complexity',         s(row[14])),
        ('Permanent / Temp',   s(row[21])),
        ('Client Owner',       s(row[16])),
        ('SAP Owner',          s(row[17])),
        ('Business Owner',     s(row[18])),
        ('Created Date',       s(row[19])),
        ('Close Date',         s(row[20])),
        ('In SOW (Interfaz)',   s(row[13])),
    ]
    rows_js = ',\n'.join(f"      ['{f}','{v}']" for f, v in fields if v)
    return (
        f"{{ title: 'Delta {s(row[0])} — {s(row[1])} · {s(row[7])}',"
        f" tableLabel: '{s(row[5][:80]) if row[5] else s(row[3])}', "
        f"headers: ['Field','Value'], rows: [\n{rows_js}\n    ] }}"
    )

# ── pending-PL-by-module cards ─────────────────────────────────────────────────
def js_pl_pending_for_mod_key(mkey):
    """Return the set of module strings that map to this mkey."""
    # reverse-map: find the module(s) whose sanitised key matches mkey
    found = []
    for m in pending_by_mod.keys():
        k = s(m).replace(' ', '_').replace('&amp;', 'AND').replace('&', 'AND').replace('-', '_')
        if k == mkey:
            found.append(m)
    return found

def js_pl_pending_rows_for_mod(mods):
    """Full PL rows for a list of module strings, filtered to Pendiente statuses."""
    lines = []
    for r in rows_p:
        m  = str(r[1] or '').strip()
        st = str(r[10] or '').strip()
        if m in mods and 'Pendiente' in st:
            lines.append(
                "      ['" + s(r[0]) + "','" + s(r[1]) + "','" + s(r[2], 45) +
                "','" + s(r[5], 75) + "','" + s(r[6], 80) + "','" + s(r[7]) +
                "','" + s(r[8]) + "','" + s(r[11]) + "','" + s(r[12]) + "','" + s(r[10]) + "']"
            )
    return ',\n'.join(lines)

# pre-build the pending-mod CARD_DATA fragment (avoids chr(39) hacks in f-string)
_pmc_parts = []
for _m, _v in sorted(pending_by_mod.items(), key=lambda x: -(x[1]['client']+x[1]['sap'])):
    _tot = _v['client'] + _v['sap']
    _mkey = s(_m).replace(' ', '_').replace('&amp;', 'AND').replace('&', 'AND').replace('-', '_')
    _mods = js_pl_pending_for_mod_key(_mkey)
    _rows = js_pl_pending_rows_for_mod(_mods)
    _pmc_parts.append(
        f"  'pl-pending-mod-{_mkey}': {{"
        f" title: 'Pending PLs — {s(_m)} ({_tot} open)',"
        f" tableLabel: 'Parking Lots pending resolution for module {s(_m)}',"
        f" headers: ['PL ID','Module','Workstream','Short Desc','Full Description','Priority','Type','SAP Owner','Client Owner','Status'],"
        f" rows: [\n{_rows}\n    ] }}"
    )
_pending_mod_cards_js = ',\n'.join(_pmc_parts)

# ── SOW-ESCOPE section: SCOPE SOW + REFERENCIA SOW lookup (not in xlsx) ───────
_SOW_SCOPE_META = {
    'Integraciones NCA (16 integraciones)':          ('Fuera de Scope',    'SOW p.22: interfaces con sistemas externos fuera de alcance'),
    'Diseño integral Real/FIFO en S/4 HANA':         ('Parcial en Scope',  'BEJ FIFO = solo Explore; SOW p.23: realización FIFO fuera de alcance'),
    'Acompañamiento en Testing y prueba unitaria':    ('Parcial en Scope',  'SOW p.9: plan/diseño/ejecución de pruebas es responsabilidad de Ternium'),
    'Fiori - Adopción de SAP Fiori UX':              ('Parcial en Scope',  'SOW p.22: procesos en SAP GUI, no Fiori; activación técnica sí en scope'),
    'Fiori - Implementacion de Fiori':               ('En Scope',          'Activación técnica de apps Fiori estándar incluida en alcance funcional'),
    'Governance y Gestión de Proyecto':              ('En Scope',          'PM SAP en equipo (Tabla 4); estructura de control definida en Sección 3'),
    'Pólizas Flex':                                  ('Fuera de Scope',    'SOW p.22: integración con Flex (sistema externo) fuera de alcance'),
    'Diseño funcional B&A':                          ('Parcial en Scope',  'Workshop A para diseño en scope; especificaciones funcionales no (SOW p.22)'),
    'Conocimiento SAP CO-PC en Explore B&A':         ('Parcial en Scope',  'Consultor CO en equipo SAP (Tabla 4); track B&A es técnico BTP/SAC'),
    'Movimientos S/4Hana para Flex':                 ('Fuera de Scope',    'Integración con Flex/SGL (sistemas externos) fuera de alcance SOW'),
    'Construcción tabla cascadeo Flex':              ('Fuera de Scope',    'Integración/cascadeo con Flex (sistema externo) fuera de alcance SOW'),
    'Relevamiento cascadeo Flex':                    ('Fuera de Scope',    'Relevamiento cascadeo Flex no mencionado en SOW; sistema externo'),
    'Diseño rentabilidad':                           ('Parcial en Scope',  'Workshop Rentabilidad en scope; alcance del diseño según SOW'),
    'Construcción análisis de rentabilidad':         ('Parcial en Scope',  'Rentabilidad BTP en scope; Ternium amplió el alcance durante el proyecto'),
    'Ponderación estándares por cluster':            ('Fuera de Scope',    "Concepto 'cluster' y SGL no mencionados en SOW; SOW p.23 excluye lo que Ternium hace"),
    'Lectura PCI':                                   ('Fuera de Scope',    'PCI (Plan Comercial Industrial) no mencionado en SOW; sistema externo'),
    'Lectura del Real de S/4Hana y transformación a Precio STD':
                                                     ('En Scope',          '33Q Actual Costing + BEQ Standard Cost en scope; tablas estándar S/4 → BTP'),
    'Modelos de datos consolidados (ej.: R100)':     ('Fuera de Scope',    'SOW p.22: solo reportes estándar SAP GUI; nuevos modelos fuera de scope'),
    'Validaciones carga Excel SGR':                  ('Fuera de Scope',    'Validaciones Excel SGR no mencionadas en SOW; workaround fuera de alcance'),
    'Diseño UX BTP':                                 ('Fuera de Scope',    'WorkZone/UX BTP no en scope; mencionado solo como evaluación futura'),
    'Uso de reportería estándar':                    ('En Scope',          'SOW p.22 reportes estándar SAP GUI disponibles y en alcance; B&A requiere construcción adicional'),
}

_TRACK_COLORS = {
    'Interfaces': 'var(--sap-orange)',
    'S/4 HANA':   'var(--sap-blue)',
    'Todos':      'var(--sap-grey)',
    'B&A':        'var(--sap-gold)',
}

def _scope_tag(scope):
    if scope == 'En Scope':       return 'tag-green'
    if scope == 'Parcial en Scope': return 'tag-blue'
    return 'tag-grey'

_sow_escope_rows = ''
for _r in sow_rows:
    _track  = str(_r[0] or '').strip()
    _comp   = str(_r[1] or '').strip()
    _res    = str(_r[2] or '').strip()
    _sit    = str(_r[3] or '').strip()
    _cls_raw = str(_r[4] or '').strip()
    _row_tag, _row_label = _cls_tag(_cls_raw)
    _scope_val, _ref_val = _SOW_SCOPE_META.get(_comp, ('—', '—'))
    _tcol = _TRACK_COLORS.get(_track, 'var(--sap-dark)')
    _sow_escope_rows += (
        f'          <tr>'
        f'<td><span style="color:{_tcol};font-weight:700;font-size:12px">{s(_track)}</span></td>'
        f'<td style="font-size:12px">{s(_comp)}</td>'
        f'<td style="font-size:12px">{s(_res)}</td>'
        f'<td style="font-size:12px">{s(_sit)}</td>'
        f'<td><span class="tag {_row_tag}">{s(_row_label)}</span></td>'
        f'<td><span class="tag {_scope_tag(_scope_val)}">{s(_scope_val)}</span></td>'
        f'<td style="font-size:11px;color:var(--sap-grey)">{s(_ref_val)}</td>'
        f'</tr>\n'
    )


_PHASE_DETAILS = [
    # (num, name, deliverables: [(activity, description, date_str)])
    (1, 'Preparación', [
        ('Kickoff del proyecto',                 'Inicio oficial FIN_CO_COGM — presentación de equipos SAP y Ternium, validación del alcance BR · CO · GT · US',       '12 Oct 2026'),
        ('Plan de gestión del proyecto',         'Documento con objetivos, metodología SAP Activate, cronograma y estructura de gobierno del proyecto',                  'Oct 2026'),
        ('Acceso y landscape SAP',               'Configuración de acceso a DEV / QAS / PRD para todos los workstreams (PP, B&A, MM-IM, CO, MM-PUR, SD)',              'Oct 2026'),
        ('Estándares del proyecto acordados',    'Convenciones de nomenclatura, documentación, control de cambios y escalación formal',                                  '23 Oct 2026'),
        ('Logística de talleres Fit-to-Standard','Programación de sesiones BA001–BA110 — calendarios confirmados por todos los países y workstreams',                   'Oct 2026'),
        ('Estructura de gobernanza',             'Comité de dirección, roles y responsabilidades, cadencia de reuniones (semanal de avance y riesgos)',                  'Oct 2026'),
        ('Quality Gate 1 — Preparación OK',      'Revisión formal de completitud de la fase: accesos listos, equipo asignado, plan de proyecto publicado',              '23 Oct 2026'),
    ]),
    (2, 'Exploración', [
        ('Talleres Fit-to-Standard',             'Sesiones BA001–BA110 — todos los workstreams · BR/CO/GT/US · ajustes al template global documentados',                'Oct–Nov 2026'),
        ('Business Process Documents (BPDs)',    'Documentación del proceso futuro por workstream: PP, B&amp;A, MM-IM, CO, MM-PUR, SD — aprobados por Ternium',         'Nov 2026'),
        ('Backlog WRICEF documentado',           '108 deltas identificados: 44 Enhancements · 41 Interfaces · 9 Nueva Configuración · 6 Reportes · 5 Migraciones',     'Nov 2026'),
        ('Parking Lots gestionados',             '271 PLs registrados · 231 cerrados (85.2%) · 27 pendientes · 22 PLs esperando respuesta cliente',                     'Nov 2026'),
        ('Cierre de deltas de Exploración',      '81 deltas abiertos (Creado) · 19 cerrados (Cerrado) · 22 obligatorios (Prioridad 1) identificados como GoLive blockers','Nov 2026'),
        ('Aprobación del diseño de solución',    'Quality Gate 2 — diseño end-to-end aprobado por cliente y SAP para entrada a Realización',                            '20 Nov 2026'),
    ]),
    (3, 'Realización', [
        ('Configuración del sistema',            'Parametrización en DEV según BPDs — PP, B&amp;A, MM-IM, CO, MM-PUR, SD para los 4 países',                           'Nov 2026–Ene 2027'),
        ('Construcción Interfaces (41 items)',   '41 interfaces en desarrollo: NCA, SGL, Flex, NCA Granel, PCI — según prioridad P1 → P2',                              'Nov 2026–Feb 2027'),
        ('Construcción Enhancements (44 items)', '44 enhancements: B&amp;A/BTP, CO cálculo de costo, PP órdenes producción, SD — diseño y desarrollo',                 'Nov 2026–Feb 2027'),
        ('Pruebas unitarias por workstream',     'Validación unitaria de cada objeto WRICEF antes del ciclo integral',                                                   'Dic 2026'),
        ('Configuración y pruebas unitarias OK', 'Milestone — cierre de la configuración base y evidencia de pruebas unitarias completas',                              '23 Dic 2026'),
        ('Ciclo 1 de Pruebas Integrales',        'Primer ciclo de integración end-to-end — identificación de defectos y corrección',                                    'Ene 2027'),
        ('Ciclo 2 de Pruebas Integrales',        'Segundo ciclo con defectos del Ciclo 1 corregidos — validación de flujos críticos de costeo y producción',            'Feb 2027'),
        ('User Acceptance Testing (UAT)',        'Pruebas de aceptación del usuario final — sign-off formal del cliente por workstream y país',                         'Feb–Mar 2027'),
        ('Preparación de datos de migración',    'Estrategia, mapping y preparación de datos para cutover — saldos iniciales, materiales, órdenes',                     'Feb 2027'),
        ('Quality Gate 3 (QG3) — Aprobación UAT','Revisión formal pre-Despliegue: UAT aprobado, defectos críticos cerrados, cutover plan listo',                       '5 Mar 2027'),
    ]),
    (4, 'Despliegue', [
        ('Capacitación de usuarios finales',     'Entrenamiento presencial y virtual para usuarios clave en BR · CO · GT · US — PP, B&amp;A, MM-IM, CO, MM-PUR, SD',  'Mar 2027'),
        ('Dry Run Cutover #1',                   'Primera simulación completa del plan de corte técnico — validación de tiempos y dependencias',                         'Mar 2027'),
        ('Dry Run Cutover #2',                   'Segunda simulación con refinamiento de tiempos — validación final del plan de cutover',                                'Mar 2027'),
        ('Go-No-Go — Revisión de preparación',   'Decisión formal de aprobación Go-Live: semáforos verde en todos los frentes · stakeholders alineados',                '24 Mar 2027'),
        ('Cutover final — corte técnico',        'Ejecución del corte y migración de saldos iniciales en PRD — ventana de cutover planificada',                         'Abr 2027'),
        ('GO-LIVE FIN_CO_COGM',                 'Sistema SAP activo en producción para BR · CO · GT · US — validación de transacciones críticas',                      '2 Abr 2027'),
        ('Validación post Go-Live',              'Verificación de flujos críticos en producción: órdenes de producción, costeo, reportes financieros',                  'Abr 2027'),
    ]),
    (5, 'Operación', [
        ('Hypercare intensivo',                  'Soporte SAP en sitio e intensivo las primeras semanas — equipo de proyecto disponible en producción',                  'Abr 2027'),
        ('Resolución de incidencias',            'Gestión y resolución de problemas encontrados en producción — defectos críticos en máxima prioridad',                 'Abr–May 2027'),
        ('Primer cierre de período contable',    'Primer cierre mensual en SAP — validación completa del proceso de costeo, finanzas y reportes B&amp;A',               'May 2027'),
        ('Transición a soporte regular (AMS)',   'Handover formal al equipo de Application Management Services — documentación de operación entregada',                  'May 2027'),
        ('Lecciones aprendidas y documentación', 'Sesión formal de lecciones aprendidas, documentación del sistema actualizada, manual de operación',                   'May 2027'),
        ('Cierre formal del proyecto',           'Aprobación del cliente, acta de cierre del proyecto, transición completa al equipo de soporte',                       '10 May 2027'),
    ]),
]

def _phase_status_label(num):
    for _n, _s, _e, _desc in _phases:
        if _phases.index((_n, _s, _e, _desc)) + 1 == num:
            st = _phase_status(_s, _e)
            if st == 'done':    return 'tag-green', '✓ Done'
            if st == 'active':  return 'tag-orange', '⚡ In Progress'
            return 'tag-grey', 'Planned'
    return 'tag-grey', 'Planned'

_phases_card_parts = []
for _pnum, _pname, _deliverables in _PHASE_DETAILS:
    _incomplete = _mpp_incomplete.get(_pnum, [])
    _end_date   = _phases[_pnum - 1][2]
    _phase_past = _today > _end_date
    if not _incomplete:
        _drows = ["      ['✓ Todas las tareas al 100%  ·  Fase completada','','✓ Completada']"]
    else:
        _drows = []
        for _task_name, _task_pct in _incomplete:
            if _phase_past and _task_pct < 100:
                _st_lbl = '⚠ Atrasada'
            elif _task_pct > 0:
                _st_lbl = '⚡ En Progreso'
            else:
                _st_lbl = 'Pendiente'
            _drows.append(f"      ['{s(_task_name)}','{_task_pct}%','{_st_lbl}']")
    _rows_js = ',\n'.join(_drows)
    _n_inc = len(_incomplete)
    _inc_label = 'Sin tareas incompletas' if _n_inc == 0 else f'{_n_inc} tarea{"s" if _n_inc > 1 else ""} incompleta{"s" if _n_inc > 1 else ""}'
    _phases_card_parts.append(
        f"  'phase-{_pnum}': {{"
        f" title: 'Fase {_pnum} — {_pname} · {_inc_label}',"
        f" tableLabel: 'Tareas con % Completado &lt; 100% · Fuente: Project_Plan_FIN_CO_COGM_Activate_BR_AMI_ES-VR02.mpp',"
        f" headers: ['Tarea / Actividad','% Completado','Estado'],"
        f" rows: [\n{_rows_js}\n    ] }}"
    )
_phases_card_data_js = ',\n'.join(_phases_card_parts)


html = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Ternium — FIN_CO_COGM Implementation Status Report</title>
<style>
  :root {{
    --sap-blue:#0070F2; --sap-dark:#1D2D3E; --sap-mid:#354A5E; --sap-light:#EBF8FF;
    --sap-gold:#E8A000; --sap-green:#107E3E; --sap-red:#BB0000; --sap-orange:#E76500;
    --sap-grey:#6A6D70; --sap-bg:#F5F6F7; --sap-border:#D9D9D9; --white:#FFFFFF;
    --radius:6px; --shadow:0 2px 8px rgba(0,0,0,0.08);
  }}
  * {{ box-sizing:border-box; margin:0; padding:0; }}
  body {{ font-family:'72','SAP72',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif; background:var(--sap-bg); color:var(--sap-dark); font-size:14px; line-height:1.5; }}
  .header {{ background:var(--sap-dark); color:var(--white); padding:0 32px; display:flex; align-items:center; justify-content:space-between; height:56px; position:sticky; top:0; z-index:100; box-shadow:0 2px 6px rgba(0,0,0,0.3); }}
  .header-brand {{ display:flex; align-items:center; gap:16px; }}
  .sap-logo {{ background:var(--sap-blue); color:white; font-weight:700; font-size:18px; padding:4px 10px; border-radius:3px; letter-spacing:1px; }}
  .header-title {{ font-size:16px; font-weight:600; opacity:0.95; }}
  .report-date {{ font-size:12px; opacity:0.7; }}
  .hero {{ background:linear-gradient(135deg,var(--sap-blue) 0%,var(--sap-mid) 100%); color:white; padding:32px 32px 28px; }}
  .hero h1 {{ font-size:24px; font-weight:700; margin-bottom:6px; }}
  .hero p {{ font-size:14px; opacity:0.85; max-width:700px; }}
  .hero-badges {{ display:flex; gap:12px; margin-top:16px; flex-wrap:wrap; }}
  .badge {{ background:rgba(255,255,255,0.15); border:1px solid rgba(255,255,255,0.25); border-radius:20px; padding:4px 14px; font-size:12px; font-weight:600; }}
  main {{ padding:24px 32px; max-width:1400px; margin:0 auto; }}
  .section-title {{ font-size:18px; font-weight:700; color:var(--sap-dark); margin:32px 0 16px; display:flex; align-items:center; gap:10px; }}
  .section-title::after {{ content:''; flex:1; height:1px; background:var(--sap-border); }}
  .section-icon {{ width:28px; height:28px; background:var(--sap-blue); border-radius:50%; display:flex; align-items:center; justify-content:center; color:white; font-size:13px; font-weight:700; flex-shrink:0; }}
  .kpi-grid {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:16px; margin-bottom:8px; }}
  .kpi-card {{ background:var(--white); border-radius:var(--radius); box-shadow:var(--shadow); padding:20px 20px 16px; border-top:4px solid var(--sap-blue); transition:transform 0.15s; cursor:pointer; }}
  .kpi-card:hover {{ transform:translateY(-2px); box-shadow:0 4px 16px rgba(0,112,242,0.15); }}
  .kpi-card.green {{ border-top-color:var(--sap-green); }} .kpi-card.red {{ border-top-color:var(--sap-red); }}
  .kpi-card.gold {{ border-top-color:var(--sap-gold); }} .kpi-card.orange {{ border-top-color:var(--sap-orange); }}
  .kpi-value {{ font-size:36px; font-weight:700; line-height:1; color:var(--sap-dark); }}
  .kpi-label {{ font-size:12px; color:var(--sap-grey); margin-top:6px; font-weight:600; text-transform:uppercase; letter-spacing:0.5px; }}
  .kpi-sub {{ font-size:11px; color:var(--sap-grey); margin-top:4px; }}
  .kpi-hint {{ font-size:10px; color:var(--sap-blue); margin-top:8px; opacity:0.7; }}
  .modal-backdrop {{ display:none; position:fixed; inset:0; background:rgba(29,45,62,0.55); z-index:200; align-items:center; justify-content:center; padding:24px; }}
  .modal-backdrop.open {{ display:flex; }}
  .modal-box {{ background:var(--white); border-radius:8px; box-shadow:0 8px 40px rgba(0,0,0,0.22); width:100%; max-width:780px; max-height:88vh; display:flex; flex-direction:column; overflow:hidden; animation:modalIn 0.18s ease; }}
  @keyframes modalIn {{ from {{ opacity:0; transform:translateY(12px) scale(0.98); }} to {{ opacity:1; transform:translateY(0) scale(1); }} }}
  .modal-header {{ padding:16px 20px; display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid var(--sap-border); background:var(--sap-dark); color:var(--white); flex-shrink:0; }}
  .modal-header-title {{ font-size:15px; font-weight:700; }}
  .modal-close {{ background:none; border:none; color:rgba(255,255,255,0.7); font-size:22px; cursor:pointer; line-height:1; padding:0 4px; }}
  .modal-close:hover {{ color:white; }}
  .modal-body {{ padding:20px; overflow-y:auto; flex:1; }}
  .modal-subtitle {{ font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:0.5px; color:var(--sap-grey); margin-bottom:10px; }}
  .modal-table-wrap {{ overflow-x:auto; border:1px solid var(--sap-border); border-radius:6px; margin-bottom:20px; }}
  .modal-table-wrap table {{ width:100%; }} .modal-table-wrap thead th {{ font-size:11px; }} .modal-table-wrap tbody td {{ font-size:12px; }}
  .notes-label {{ font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:0.5px; color:var(--sap-grey); margin-bottom:6px; }}
  .notes-area {{ width:100%; height:96px; border:1px solid var(--sap-border); border-radius:6px; padding:10px 12px; font-size:13px; font-family:inherit; resize:vertical; outline:none; transition:border-color 0.15s; color:var(--sap-dark); }}
  .notes-area:focus {{ border-color:var(--sap-blue); }}
  .notes-footer {{ display:flex; align-items:center; justify-content:space-between; margin-top:8px; }}
  .char-counter {{ font-size:11px; color:var(--sap-grey); }} .char-counter.warn {{ color:var(--sap-orange); font-weight:700; }}
  .save-btn {{ background:var(--sap-blue); color:white; border:none; border-radius:4px; padding:7px 20px; font-size:13px; font-weight:600; cursor:pointer; transition:background 0.15s; }}
  .save-btn:hover {{ background:#0058c1; }}
  .save-flash {{ font-size:12px; color:var(--sap-green); font-weight:700; opacity:0; transition:opacity 0.3s; margin-right:12px; }}
  .save-flash.show {{ opacity:1; }}
  .filter-bar {{ display:flex; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:14px; padding:10px 12px; background:var(--sap-bg); border-radius:6px; border:1px solid var(--sap-border); }}
  .filter-bar-label {{ font-size:11px; font-weight:700; color:var(--sap-grey); text-transform:uppercase; letter-spacing:0.5px; margin-right:4px; }}
  .filter-pill {{ padding:4px 12px; border-radius:12px; border:1px solid var(--sap-border); background:var(--white); font-size:11px; font-weight:600; cursor:pointer; color:var(--sap-dark); transition:all 0.12s; }}
  .filter-pill:hover {{ border-color:var(--sap-blue); color:var(--sap-blue); }} .filter-pill.active {{ background:var(--sap-blue); color:white; border-color:var(--sap-blue); }}
  .pill-count {{ opacity:0.75; font-size:10px; }} .modal-count {{ font-size:11px; color:var(--sap-grey); margin-left:auto; white-space:nowrap; }}
  .phase-timeline {{ display:grid; grid-template-columns:repeat(5,1fr); gap:0; background:var(--white); border-radius:var(--radius); box-shadow:var(--shadow); overflow:hidden; }}
  .phase {{ padding:20px 16px; border-right:1px solid var(--sap-border); }} .phase:last-child {{ border-right:none; }}
  .phase-num {{ width:32px; height:32px; border-radius:50%; display:flex; align-items:center; justify-content:center; font-weight:700; font-size:14px; margin-bottom:10px; }}
  .phase-name {{ font-size:13px; font-weight:700; color:var(--sap-dark); margin-bottom:4px; }}
  .phase-desc {{ font-size:11px; color:var(--sap-grey); margin-bottom:12px; line-height:1.4; }}
  .phase-status-pill {{ display:inline-block; padding:3px 10px; border-radius:12px; font-size:11px; font-weight:700; text-transform:uppercase; }}
  .pill-done {{ background:#E6F4EE; color:var(--sap-green); }} .pill-active {{ background:#FEF3E2; color:var(--sap-orange); }} .pill-pending {{ background:#F5F6F7; color:var(--sap-grey); }}
  .pill-delayed {{ background:#FFF0E0; color:var(--sap-orange); }}
  .phase.done {{ border-top:4px solid var(--sap-green); }} .phase.active {{ border-top:4px solid var(--sap-gold); }} .phase.pending {{ border-top:4px solid var(--sap-border); }}
  .phase.delayed {{ border-top:4px solid var(--sap-orange); background:#FFFAF5; }}
  .phase.done .phase-num {{ background:#E6F4EE; color:var(--sap-green); }} .phase.active .phase-num {{ background:#FEF3E2; color:var(--sap-gold); }} .phase.pending .phase-num {{ background:#F5F6F7; color:var(--sap-grey); }}
  .phase.delayed .phase-num {{ background:#FFF0E0; color:var(--sap-orange); }}
  .delay-badge {{ font-size:10px; color:var(--sap-orange); font-weight:700; margin-top:6px; }}
  .phase-progress {{ margin-top:12px; }}
  .progress-bar-bg {{ height:6px; background:var(--sap-border); border-radius:3px; overflow:hidden; margin-top:4px; }}
  .progress-bar-fill {{ height:100%; border-radius:3px; transition:width 0.6s ease; }}
  .fill-green {{ background:var(--sap-green); }} .fill-gold {{ background:var(--sap-gold); }} .fill-grey {{ background:var(--sap-border); }} .fill-orange {{ background:var(--sap-orange); }}
  .phase-pct {{ font-size:11px; color:var(--sap-grey); font-weight:600; }}
  .ws-grid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(260px,1fr)); gap:16px; }}
  .ws-card {{ background:var(--white); border-radius:var(--radius); cursor:pointer; transition:transform 0.15s,box-shadow 0.15s; box-shadow:var(--shadow); overflow:hidden; }}
  .ws-card:hover {{ transform:translateY(-2px); box-shadow:0 4px 16px rgba(0,112,242,0.13); }}
  .ws-card-header {{ padding:12px 16px; display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid var(--sap-border); }}
  .ws-module {{ font-weight:700; font-size:14px; }} .ws-badge {{ padding:2px 9px; border-radius:10px; font-size:11px; font-weight:700; }}
  .ws-card-body {{ padding:14px 16px; }} .ws-stat-row {{ display:flex; justify-content:space-between; margin-bottom:8px; font-size:12px; }}
  .ws-stat-label {{ color:var(--sap-grey); }} .ws-stat-value {{ font-weight:600; }}
  .ws-mini-bar {{ display:flex; height:8px; border-radius:4px; overflow:hidden; margin-top:10px; gap:1px; }} .ws-mini-seg {{ flex:1; }}
  .charts-row {{ display:grid; grid-template-columns:1fr 1fr; gap:16px; }}
  .chart-card {{ background:var(--white); border-radius:var(--radius); box-shadow:var(--shadow); padding:20px; }}
  .chart-title {{ font-size:14px; font-weight:700; margin-bottom:16px; color:var(--sap-dark); }}
  .bar-chart {{ display:flex; flex-direction:column; gap:10px; }}
  .bar-row {{ display:flex; align-items:center; gap:10px; }}
  .bar-label {{ font-size:12px; width:160px; flex-shrink:0; color:var(--sap-dark); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
  .bar-track {{ flex:1; height:20px; background:var(--sap-bg); border-radius:3px; overflow:hidden; }}
  .bar-fill {{ height:100%; border-radius:3px; display:flex; align-items:center; padding-left:6px; color:white; font-size:11px; font-weight:600; transition:width 0.6s ease; }}
  .bar-count {{ font-size:12px; font-weight:700; width:30px; text-align:right; flex-shrink:0; }}
  .bar-clickable {{ cursor:pointer; border-radius:4px; padding:2px 4px; margin:-2px -4px; transition:background 0.12s; }}
  .bar-clickable:hover {{ background:var(--sap-light); }}
  .bar-clickable:hover .bar-label {{ color:var(--sap-blue); }}
  .row-clickable {{ cursor:pointer; transition:background 0.12s; }}
  .row-clickable:hover {{ background:var(--sap-light) !important; }}
  .row-clickable td:first-child::after {{ content:' ▸'; font-size:10px; color:var(--sap-blue); opacity:0; transition:opacity 0.12s; }}
  .row-clickable:hover td:first-child::after {{ opacity:1; }}
  .table-card {{ background:var(--white); border-radius:var(--radius); box-shadow:var(--shadow); overflow:hidden; }}
  .table-header {{ padding:16px 20px; display:flex; align-items:center; justify-content:space-between; border-bottom:1px solid var(--sap-border); }}
  .table-title {{ font-size:14px; font-weight:700; }}
  table {{ width:100%; border-collapse:collapse; }}
  thead th {{ background:var(--sap-bg); padding:10px 14px; text-align:left; font-size:11px; font-weight:700; text-transform:uppercase; letter-spacing:0.5px; color:var(--sap-grey); border-bottom:1px solid var(--sap-border); }}
  tbody td {{ padding:10px 14px; font-size:13px; border-bottom:1px solid var(--sap-bg); vertical-align:top; }}
  tbody tr:hover {{ background:var(--sap-light); }}
  .tag {{ display:inline-block; padding:2px 8px; border-radius:10px; font-size:11px; font-weight:600; }}
  .tag-green {{ background:#E6F4EE; color:var(--sap-green); }} .tag-red {{ background:#FCEAEA; color:var(--sap-red); }}
  .tag-orange {{ background:#FEF3E2; color:var(--sap-orange); }} .tag-blue {{ background:#E8F3FF; color:var(--sap-blue); }}
  .tag-grey {{ background:#F5F6F7; color:var(--sap-grey); }} .tag-gold {{ background:#FEF7E0; color:var(--sap-gold); }}
  footer {{ margin-top:48px; padding:20px 32px; background:var(--sap-dark); color:rgba(255,255,255,0.5); font-size:12px; text-align:center; }}
  @media print {{ .header {{ position:static; }} .kpi-card:hover {{ transform:none; }} main {{ padding:16px; }} }}
  @media (max-width:900px) {{ .phase-timeline {{ grid-template-columns:1fr; }} .charts-row {{ grid-template-columns:1fr; }} main {{ padding:16px; }} }}
</style>
</head>
<body>

<header class="header">
  <div class="header-brand">
    <span class="sap-logo">SAP</span>
    <span class="header-title">Ternium — FIN_CO_COGM Implementation Status Report</span>
  </div>
  <span class="report-date">Report Date: {today}</span>
</header>

<div class="hero">
  <h1>Ternium S/4HANA Implementation — FIN_CO_COGM Activation</h1>
  <p>FIN · CO · COGM · B&amp;A workstreams — Brasil, Colombia, Guatemala, Estados Unidos. SAP Activate Methodology — 5-Phase Governance View. Go-Live: 02 Abr 2027.</p>
  <div class="hero-badges">
    <span class="badge">SAP Activate</span>
    <span class="badge">FIN · CO · COGM · B&amp;A</span>
    <span class="badge">BR · CO · GT · US</span>
    <span class="badge">{total_d} Deltas</span>
    <span class="badge">{total_p} Parking Lots</span>
    <span class="badge">Go-Live 02 Abr 2027</span>
  </div>
</div>

<main>

  <div class="section-title"><span class="section-icon">◆</span> Executive Summary</div>
  <div class="kpi-grid">
    <div class="kpi-card" data-card="total-deltas" onclick="openModal('total-deltas')">
      <div class="kpi-value">{total_d}</div>
      <div class="kpi-label">Total Deltas / GAPs</div>
      <div class="kpi-sub">Across all modules</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card red" data-card="open-deltas" onclick="openModal('open-deltas')">
      <div class="kpi-value">{open_d}</div>
      <div class="kpi-label">Open (Creado)</div>
      <div class="kpi-sub">{pct(open_d, total_d)}% of total</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card green" data-card="closed-deltas" onclick="openModal('closed-deltas')">
      <div class="kpi-value">{closed_d}</div>
      <div class="kpi-label">Closed Deltas</div>
      <div class="kpi-sub">{pct(closed_d, total_d)}% resolved</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card gold" data-card="mandatory-deltas" onclick="openModal('mandatory-deltas')">
      <div class="kpi-value">{mand_d}</div>
      <div class="kpi-label">Mandatory Deltas</div>
      <div class="kpi-sub">Priority 1 – GoLive blockers</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card" data-card="total-pl" onclick="openModal('total-pl')">
      <div class="kpi-value">{total_p}</div>
      <div class="kpi-label">Parking Lots</div>
      <div class="kpi-sub">Total raised</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card green" data-card="pl-closed" onclick="openModal('pl-closed')">
      <div class="kpi-value">{pl_closed}</div>
      <div class="kpi-label">PLs Closed</div>
      <div class="kpi-sub">{pl_clos_pct}% closure rate</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card orange" data-card="pl-pending" onclick="openModal('pl-pending')">
      <div class="kpi-value">{pl_pending}</div>
      <div class="kpi-label">PLs Pending</div>
      <div class="kpi-sub">{pl_pc} client · {pl_ps} SAP</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
    <div class="kpi-card gold" data-card="interfaces" onclick="openModal('interfaces')">
      <div class="kpi-value">{iface_d + enh_d}</div>
      <div class="kpi-label">Interfaces &amp; Enhancements</div>
      <div class="kpi-sub">{iface_d} interfaces + {enh_d} enhancements</div>
      <div class="kpi-hint">▸ Click to view details</div>
    </div>
  </div>

  <div class="section-title"><span class="section-icon">▶</span> SAP Activate — 5 Phases <span style="font-size:11px;font-weight:400;color:var(--sap-grey);margin-left:8px;">Source: Project_Plan_FIN_CO_COGM_Activate_BR_AMI_ES-VR02 · BR · CO · GT · US</span></div>
  <div class="phase-timeline">
{phases_html}
  </div>

  <div class="section-title" style="margin-top:24px"><span class="section-icon">◆</span> Key Milestones</div>
  <div class="table-card">
    <div class="table-header">
      <span class="table-title">Project Milestones — FIN_CO_COGM Activation · Go-Live 02 Apr 2027</span>
      <span class="tag tag-blue">BR · CO · GT · US</span>
    </div>
    <table>
      <thead><tr><th>Date</th><th>Milestone</th><th>Phase</th><th>Status</th></tr></thead>
      <tbody>
{_ms_rows_html}      </tbody>
    </table>
  </div>

  <div class="section-title"><span class="section-icon">▤</span> Workstream Status</div>
  <div class="ws-grid">

    <div class="ws-card" onclick="openModal('ws-pp')">
      <div class="ws-card-header" style="border-left:4px solid #0070F2;">
        <span class="ws-module">PP — Production Planning</span>
        <span class="ws-badge tag-blue">{mod_d.get('PP',0)} Deltas</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{pp_bar[0]} · {pp_bar[1]} · {pp_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(pp_rows)} total</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Key risk</span><span class="ws-stat-value">NCA MX integrations</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{pp_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{pp_bar[1]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(pp_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-ba')">
      <div class="ws-card-header" style="border-left:4px solid #E8A000;">
        <span class="ws-module">B&amp;A — Budget &amp; Analytics</span>
        <span class="ws-badge tag-gold">{mod_d.get('B&A',0)} Deltas</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{ba_bar[0]} · {ba_bar[1]} · {ba_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(ba_rows)} total</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Key risk</span><span class="ws-stat-value">SAC + DSP scope</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{ba_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{ba_bar[1]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(ba_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-mmim')">
      <div class="ws-card-header" style="border-left:4px solid #107E3E;">
        <span class="ws-module">MM-IM — Inventory Mgmt</span>
        <span class="ws-badge tag-green">{mod_d.get('MM-IM',0)} Deltas</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{mmim_bar[0]} · {mmim_bar[1]} · {mmim_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(mmim_rows)} total</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">PLs AR</span><span class="ws-stat-value">{mod_p.get("AR-MM-IM",0)} Argentina scope</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{mmim_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{max(mmim_bar[1],1)}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(mmim_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-co')">
      <div class="ws-card-header" style="border-left:4px solid #BB0000;">
        <span class="ws-module">CO — Controlling</span>
        <span class="ws-badge tag-red">{mod_d.get('CO',0)} Deltas + {mod_d.get('B&A + CO',0)} Cross</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{co_bar[0]} · {co_bar[1]} · {co_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(co_rows)} total (highest)</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">PLs AR</span><span class="ws-stat-value">{mod_p.get("AR-CO",0)} Argentina scope</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{co_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{max(co_bar[1],1)}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(co_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-mmpur')">
      <div class="ws-card-header" style="border-left:4px solid #6A6D70;">
        <span class="ws-module">MM-PUR — Purchasing</span>
        <span class="ws-badge tag-grey">{mod_d.get('MM-PUR',0)} Deltas</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{mmpur_bar[0]} · {mmpur_bar[1]} · {mmpur_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(mmpur_rows)} total</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">PLs AR</span><span class="ws-stat-value">{mod_p.get("AR-MM-PUR",0)} Argentina scope</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{mmpur_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{max(mmpur_bar[1],1)}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(mmpur_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-sd')">
      <div class="ws-card-header" style="border-left:4px solid #E76500;">
        <span class="ws-module">SD — Sales &amp; Distribution</span>
        <span class="ws-badge tag-orange">{mod_d.get('SD',0)} Deltas</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Open / Closed / Other</span><span class="ws-stat-value">{sd_bar[0]} · {sd_bar[1]} · {sd_bar[2]}</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Parking Lots</span><span class="ws-stat-value">{len(sd_rows)} total</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">PLs AR</span><span class="ws-stat-value">{mod_p.get("AR-SD",0)} Argentina scope</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{sd_bar[0]}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{max(sd_bar[1],1)}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-grey);flex:{max(sd_bar[2],1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view PL details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-matcluster')">
      <div class="ws-card-header" style="border-left:4px solid #5C2D91;">
        <span class="ws-module">Material Cluster — Situación Actual</span>
        <span class="ws-badge" style="background:#EDE7F6;color:#5C2D91;">5 Countries</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Template Global</span><span class="ws-stat-value">MTS — Usiminas model</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Exceptions</span><span class="ws-stat-value">Centro América · Colombia</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Key issue</span><span class="ws-stat-value">Prod. vendido ≠ costeado</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:#5C2D91;flex:3"></div>
          <div class="ws-mini-seg" style="background:var(--sap-orange);flex:2"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:2"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view country details</div>
      </div>
    </div>

    <div class="ws-card" onclick="openModal('ws-sow')" style="grid-column:span 2">
      <div class="ws-card-header" style="border-left:4px solid #BB0000;">
        <span class="ws-module">SOW — Comparación SOW vs. Situación Real</span>
        <span class="ws-badge tag-red">{sow_nocumplido} No cumplido</span>
        <span class="ws-badge tag-orange" style="margin-left:4px">{sow_parcial} Parcial</span>
        <span class="ws-badge tag-green" style="margin-left:4px">{sow_cumplido} Cumplido</span>
      </div>
      <div class="ws-card-body">
        <div class="ws-stat-row"><span class="ws-stat-label">Total compromisos SOW</span><span class="ws-stat-value">{sow_total} ítems</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Adicionales fuera de alcance</span><span class="ws-stat-value">{len(add_rows)} items (B&amp;A · S/4 track)</span></div>
        <div class="ws-stat-row"><span class="ws-stat-label">Track con mayor brecha</span><span class="ws-stat-value">B&amp;A — {sum(1 for r in sow_rows if str(r[0] or '')=='B&A' and 'No cumplido' in str(r[4] or ''))} No cumplido</span></div>
        <div class="ws-mini-bar">
          <div class="ws-mini-seg" style="background:var(--sap-red);flex:{sow_nocumplido}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-orange);flex:{sow_parcial}"></div>
          <div class="ws-mini-seg" style="background:var(--sap-green);flex:{max(sow_cumplido,1)}"></div>
        </div>
        <div class="kpi-hint" style="margin-top:10px">▸ Click to view full SOW comparison</div>
      </div>
    </div>

  </div>

  <div class="section-title"><span class="section-icon">▣</span> Delta / GAP Analysis</div>
  <div class="charts-row">
    <div class="chart-card">
      <div class="chart-title">Deltas by Status <span style="font-size:10px;color:var(--sap-blue);font-weight:400;margin-left:6px;">▸ click a bar to drill in</span></div>
      <div class="bar-chart">
        <div class="bar-row bar-clickable" onclick="openModal('bar-status-Creado')" title="Click to view open deltas"><span class="bar-label">Creado (Open)</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(open_d,total_d)}%;background:var(--sap-red);">{open_d}</div></div><span class="bar-count">{open_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-status-Cerrado')" title="Click to view closed deltas"><span class="bar-label">Cerrado (Closed)</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(closed_d,total_d)}%;background:var(--sap-green);">{closed_d}</div></div><span class="bar-count">{closed_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-status-Aprobado')" title="Click to view approved deltas"><span class="bar-label">Aprobado</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(aprov_d,total_d)}%;background:var(--sap-blue);">{aprov_d}</div></div><span class="bar-count">{aprov_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-status-Cancelado')" title="Click to view cancelled deltas"><span class="bar-label">Cancelado</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(cancel_d,total_d)}%;background:var(--sap-grey);">{cancel_d}</div></div><span class="bar-count">{cancel_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-status-Rechazado')" title="Click to view rejected deltas"><span class="bar-label">Rechazado</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(reject_d,total_d)}%;background:var(--sap-orange);">{reject_d}</div></div><span class="bar-count">{reject_d}</span></div>
      </div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Deltas by Type <span style="font-size:10px;color:var(--sap-blue);font-weight:400;margin-left:6px;">▸ click a bar to drill in</span></div>
      <div class="bar-chart">
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-enh')" title="Click to view Enhancement deltas"><span class="bar-label">Enhancement</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(enh_d,total_d)}%;background:var(--sap-blue);">{enh_d}</div></div><span class="bar-count">{enh_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-iface')" title="Click to view Interface deltas"><span class="bar-label">Interface</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(iface_d,total_d)}%;background:var(--sap-orange);">{iface_d}</div></div><span class="bar-count">{iface_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-newcfg')" title="Click to view New Configuration deltas"><span class="bar-label">New Configuration</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(newcfg_d,total_d)}%;background:var(--sap-gold);">{newcfg_d}</div></div><span class="bar-count">{newcfg_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-rep')" title="Click to view Report deltas"><span class="bar-label">Report</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(rep_d,total_d)}%;background:var(--sap-mid);">{rep_d}</div></div><span class="bar-count">{rep_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-mig')" title="Click to view Migration deltas"><span class="bar-label">Migration</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(mig_d,total_d)}%;background:var(--sap-grey);">{mig_d}</div></div><span class="bar-count">{mig_d}</span></div>
        <div class="bar-row bar-clickable" onclick="openModal('bar-type-other')" title="Click to view Other type deltas"><span class="bar-label">Other</span><div class="bar-track"><div class="bar-fill" style="width:{bpct(other_d,total_d)}%;background:#9E9E9E;">{other_d}</div></div><span class="bar-count">{other_d}</span></div>
      </div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Deltas by Module <span style="font-size:10px;color:var(--sap-blue);font-weight:400;margin-left:6px;">▸ click a bar to drill in</span></div>
      <div class="bar-chart">
{mod_bars_html}      </div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Parking Lots by Status <span style="font-size:10px;color:var(--sap-blue);font-weight:400;margin-left:6px;">▸ click a bar to drill in</span></div>
      <div class="bar-chart">
{pl_bars_html}      </div>
    </div>
  </div>

  <div class="section-title"><span class="section-icon">⚠</span> Open Priority Items — GoLive Risk</div>
  <div class="table-card">
    <div class="table-header">
      <span class="table-title">Priority 1 &amp; 2 Open Deltas</span>
      <span style="display:flex;align-items:center;gap:12px">
        <span style="font-size:10px;color:var(--sap-blue);">▸ click a row to view full detail</span>
        <span class="tag tag-red">{len(open_p12)} items shown — resolve before Realize phase</span>
      </span>
    </div>
    <table>
      <thead><tr><th>Delta ID</th><th>Module</th><th>Description</th><th>Priority</th><th>Type</th><th>Status</th></tr></thead>
      <tbody>
{open_rows_html}      </tbody>
    </table>
  </div>

  <div class="section-title" style="margin-top:32px"><span class="section-icon">⏳</span> Parking Lots — Pending Resolution</div>
  <div class="table-card">
    <div class="table-header">
      <span class="table-title">Items Awaiting Client or SAP Response</span>
      <span style="display:flex;align-items:center;gap:12px">
        <span style="font-size:10px;color:var(--sap-blue);">▸ click a row to view pending PL list</span>
        <span class="tag tag-orange">{pl_pending} open items</span>
      </span>
    </div>
    <table>
      <thead><tr><th>Module</th><th>Pending Client</th><th>Pending SAP</th><th>Total Open</th><th>Priority Type</th></tr></thead>
      <tbody>
{pending_rows_html}      </tbody>
    </table>
  </div>

  <div class="section-title" style="margin-top:32px"><span class="section-icon">!</span> Key Risks &amp; Recommendations</div>
  <div class="charts-row">
    <div class="chart-card">
      <div class="chart-title">Top Risks</div>
      <table style="font-size:12px">
        <thead><tr><th>Risk</th><th>Impact</th><th>Owner</th></tr></thead>
        <tbody>
          <tr><td>{open_d} open deltas entering Realize with no approved solution</td><td><span class="tag tag-red">High</span></td><td>PMO</td></tr>
          <tr><td>NCA MX interfaces (mandatory PP deltas) undefined</td><td><span class="tag tag-red">High</span></td><td>PP WS Lead</td></tr>
          <tr><td>{pl_pc} PLs pending client response — blocking configuration</td><td><span class="tag tag-orange">Medium</span></td><td>Client SMEs</td></tr>
          <tr><td>B&amp;A SAC scope creep (enhancements out of SOW)</td><td><span class="tag tag-orange">Medium</span></td><td>B&amp;A Lead</td></tr>
          <tr><td>CO PLs highest volume ({len(co_rows)}) — standard cost design risk</td><td><span class="tag tag-orange">Medium</span></td><td>CO WS Lead</td></tr>
        </tbody>
      </table>
    </div>
    <div class="chart-card">
      <div class="chart-title">Recommendations for Next Sprint</div>
      <table style="font-size:12px">
        <thead><tr><th>#</th><th>Action</th><th>Phase</th></tr></thead>
        <tbody>
          <tr><td>1</td><td>Prioritize resolution of {mand_open_d} open Priority-1 deltas before Realize entry</td><td>Explore → Realize</td></tr>
          <tr><td>2</td><td>Schedule interface design sessions for all {iface_d} Interface-type deltas</td><td>Explore</td></tr>
          <tr><td>3</td><td>Escalate {pl_pc} client-pending PLs in next Steering Committee</td><td>Governance</td></tr>
          <tr><td>4</td><td>Conduct GoLive strategy session for Permanent vs Temporary GAPs</td><td>Explore</td></tr>
          <tr><td>5</td><td>Baseline project plan in MS Project with Realize milestones</td><td>Prepare → Realize</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <div class="section-title" style="margin-top:32px"><span class="section-icon">◆</span> SoW-Escope — Comparación SOW vs. Situación Real</div>
  <div style="font-size:12px;color:var(--sap-grey);margin:-8px 0 14px">Compromisos SAP vs. Resultado Real · Fuente: <strong>Puntos SOW SAP v2</strong> vs. <strong>SOW_PoC_Ternium</strong></div>
  <div class="table-card">
    <div class="table-header">
      <span class="table-title">Análisis de cumplimiento de compromisos SOW · {sow_total} ítems</span>
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
        <span class="tag tag-red">{sow_nocumplido} No cumplido</span>
        <span class="tag tag-orange">{sow_parcial} Parcial</span>
        <span class="tag tag-green">{sow_cumplido} Cumplido</span>
      </div>
    </div>
    <div style="overflow-x:auto">
      <table>
        <thead>
          <tr>
            <th style="min-width:80px">TRACK</th>
            <th style="min-width:160px">SOW / COMPROMISO</th>
            <th style="min-width:180px">RESULTADO ESPERADO</th>
            <th style="min-width:220px">SITUACIÓN REAL</th>
            <th style="min-width:100px">CLASIFICACIÓN</th>
            <th style="min-width:110px">SCOPE SOW</th>
            <th style="min-width:190px">REFERENCIA SOW</th>
          </tr>
        </thead>
        <tbody>
{_sow_escope_rows}        </tbody>
      </table>
    </div>
  </div>

</main>

<footer>
  Ternium FIN_CO_COGM Implementation Status Report · Auto-generated from source xlsx · {today} · SAP Global Delivery Hub Americas
</footer>

<!-- MODAL -->
<div class="modal-backdrop" id="modal-backdrop" onclick="handleBackdropClick(event)">
  <div class="modal-box" id="modal-box">
    <div class="modal-header">
      <span class="modal-header-title" id="modal-title">Details</span>
      <button class="modal-close" id="modal-close-btn" onclick="closeModal()">&#10005;</button>
    </div>
    <div class="modal-body">
      <div class="modal-subtitle" id="modal-table-label">Related Items</div>
      <div id="modal-filter-bar" class="filter-bar" style="display:none">
        <span class="filter-bar-label">Filter by Status:</span>
        <span id="modal-filter-pills"></span>
        <span class="modal-count" id="modal-count"></span>
      </div>
      <div class="modal-table-wrap">
        <table><thead id="modal-thead"></thead><tbody id="modal-tbody"></tbody></table>
      </div>
      <div class="notes-label">Notes</div>
      <textarea class="notes-area" id="modal-notes" maxlength="500" placeholder="Add your notes here (max 500 characters)&#8230;"></textarea>
      <div class="notes-footer">
        <span class="char-counter" id="char-counter">500 characters remaining</span>
        <div style="display:flex;align-items:center">
          <span class="save-flash" id="save-flash">Saved &#10003;</span>
          <button class="save-btn" onclick="saveNote()">Save Note</button>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
const CARD_DATA = {{
{_phases_card_data_js},
  'total-deltas': {{
    title: 'Total Deltas / GAPs — {total_d} Items',
    tableLabel: 'All Deltas by Module',
    headers: ['Module', 'Total Deltas', 'Open', 'Top Type'],
    rows: [
{total_deltas_js}
    ]
  }},
  'open-deltas': {{
    title: 'Open Deltas (Creado) — {open_d} Items',
    tableLabel: 'Open Deltas requiring resolution',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Type'],
    rows: [
{open_modal_js}
    ]
  }},
  'closed-deltas': {{
    title: 'Closed Deltas — {closed_d} Items',
    tableLabel: 'Resolved and closed deltas',
    headers: ['Module', 'Count Closed', 'Status', 'Resolution Type'],
    rows: [
{closed_modal_js}
    ]
  }},
  'mandatory-deltas': {{
    title: 'Mandatory Deltas (Priority 1) — {mand_d} GoLive Blockers',
    tableLabel: 'Priority 1 – must be resolved before GoLive',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{mand_modal_js}
    ]
  }},
  'total-pl': {{
    title: 'Parking Lots — {total_p} Total',
    tableLabel: 'Distribution across workstreams',
    headers: ['Module', 'Total PLs', 'Closed', 'Pending Client', 'Pending SAP'],
    rows: [
{total_pl_js}
    ]
  }},
  'pl-closed': {{
    title: 'Parking Lots Closed — {pl_closed} ({pl_clos_pct}%)',
    tableLabel: 'Closed parking lots by module',
    headers: ['Module', 'Closed', '% of Module', 'Total PLs'],
    rows: [
{pl_closed_js}
    ]
  }},
  'pl-pending': {{
    title: 'Parking Lots Pending — {pl_pending} Open',
    tableLabel: 'Items awaiting response — escalation required',
    headers: ['Module', 'Pending Client', 'Pending SAP', 'Total', 'Risk'],
    rows: [
{pl_pending_js}
    ]
  }},
  'interfaces': {{
    title: 'Interfaces &amp; Enhancements — {iface_d + enh_d} Items',
    tableLabel: '{iface_d} Interface-type + {enh_d} Enhancement-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Type', 'Priority'],
    rows: [
{iface_modal_js}
    ]
  }},
  'ws-pp': {{
    title: 'PP — Production Planning · Parking Lots',
    tableLabel: 'All {len(pp_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(pp_rows)}
    ]
  }},
  'ws-ba': {{
    title: 'B&amp;A — Budget &amp; Analytics · Parking Lots',
    tableLabel: 'All {len(ba_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(ba_rows)}
    ]
  }},
  'ws-mmim': {{
    title: 'MM-IM — Inventory Mgmt · Parking Lots',
    tableLabel: 'All {len(mmim_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(mmim_rows)}
    ]
  }},
  'ws-co': {{
    title: 'CO — Controlling · Parking Lots',
    tableLabel: 'All {len(co_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(co_rows)}
    ]
  }},
  'ws-mmpur': {{
    title: 'MM-PUR — Purchasing · Parking Lots',
    tableLabel: 'All {len(mmpur_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(mmpur_rows)}
    ]
  }},
  'ws-sd': {{
    title: 'SD — Sales &amp; Distribution · Parking Lots',
    tableLabel: 'All {len(sd_rows)} Parking Lots for this workstream',
    headers: ['PL ID', 'Module', 'Workstream', 'Description', 'Priority', 'Type', 'Status'],
    rows: [
{js_pl_rows(sd_rows)}
    ]
  }},
  'ws-matcluster': {{
    title: 'Material Cluster — Situación Actual por País',
    tableLabel: 'Estado de implementación del template global de Material Cluster',
    headers: ['País / Región', 'Situación Actual', 'Template Global', 'Solución Usiminas', 'Next Step'],
    rows: [
{js_mc_rows()}
    ]
  }},
  'ws-sow': {{
    title: 'SOW — Comparación SOW vs. Situación Real ({sow_total} compromisos)',
    tableLabel: 'Estado de cumplimiento de los compromisos del SOW · {sow_nocumplido} No cumplido · {sow_parcial} Parcial · {sow_cumplido} Cumplido',
    headers: ['Track', 'SOW / Compromiso', 'Resultado Esperado', 'Situación Real', 'Clasificación'],
    rows: [
{js_sow_rows()}
    ]
  }},
  'ws-sow-adicionales': {{
    title: 'Adicionales fuera de alcance SOW — {len(add_rows)} ítems',
    tableLabel: 'Temas adicionales realizados fuera del alcance del SOW original',
    headers: ['ID', 'Track', 'Tema Adicional', 'Solución'],
    rows: [
{js_add_rows()}
    ]
  }},

  // ── bar-drill: Deltas by Status ───────────────────────────────────────────
  'bar-status-Creado': {{
    title: 'Open Deltas — Creado ({open_d} items)',
    tableLabel: 'All deltas with status Creado (awaiting resolution)',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Status', 'Type'],
    rows: [
{status_rows_js('Creado')}
    ]
  }},
  'bar-status-Cerrado': {{
    title: 'Closed Deltas — Cerrado ({closed_d} items)',
    tableLabel: 'All deltas with status Cerrado (resolved)',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Status', 'Type'],
    rows: [
{status_rows_js('Cerrado')}
    ]
  }},
  'bar-status-Aprobado': {{
    title: 'Approved Deltas — Aprobado ({aprov_d} items)',
    tableLabel: 'All deltas with status Aprobado',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Status', 'Type'],
    rows: [
{status_rows_js('Aprobado')}
    ]
  }},
  'bar-status-Cancelado': {{
    title: 'Cancelled Deltas — Cancelado ({cancel_d} items)',
    tableLabel: 'All deltas with status Cancelado',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Status', 'Type'],
    rows: [
{cancelado_rows_js()}
    ]
  }},
  'bar-status-Rechazado': {{
    title: 'Rejected Deltas — Rechazado ({reject_d} items)',
    tableLabel: 'All deltas with status Rechazado',
    headers: ['Delta ID', 'Module', 'Description', 'Priority', 'Status', 'Type'],
    rows: [
{status_rows_js('Rechazado')}
    ]
  }},

  // ── bar-drill: Deltas by Type ─────────────────────────────────────────────
  'bar-type-enh': {{
    title: 'Enhancement Deltas ({enh_d} items)',
    tableLabel: 'All Enhancement-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: 'nhace' in str(r[12] or ''))}
    ]
  }},
  'bar-type-iface': {{
    title: 'Interface Deltas ({iface_d} items)',
    tableLabel: 'All Interface-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: 'Interfaz' in str(r[12] or ''))}
    ]
  }},
  'bar-type-newcfg': {{
    title: 'New Configuration Deltas ({newcfg_d} items)',
    tableLabel: 'All Nueva Configuración-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: 'Nueva' in str(r[12] or ''))}
    ]
  }},
  'bar-type-rep': {{
    title: 'Report Deltas ({rep_d} items)',
    tableLabel: 'All Reporte-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: 'Reporte' in str(r[12] or ''))}
    ]
  }},
  'bar-type-mig': {{
    title: 'Migration Deltas ({mig_d} items)',
    tableLabel: 'All Conversion/Migración-type deltas',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: 'Migra' in str(r[12] or '') or 'Conver' in str(r[12] or ''))}
    ]
  }},
  'bar-type-other': {{
    title: 'Other Type Deltas ({other_d} items)',
    tableLabel: 'Deltas with types not fitting standard categories (Cambio Operativo TX, Sin Definir, etc.)',
    headers: ['Delta ID', 'Module', 'Description', 'Status', 'Type'],
    rows: [
{type_rows_js(lambda r: str(r[12] or '').strip() not in ('', None) and not any(x in str(r[12] or '') for x in ('nhace','Interfaz','Nueva','Reporte','Migra','Conver')))}
    ]
  }},

  // ── bar-drill: Deltas by Module (dynamic, one entry per module) ────────────
  {', '.join(f"'bar-mod-{s(m).replace(' ','_').replace('&amp;','AND').replace('&','AND')}': {{ title: '{s(m)} Module — {c} Deltas', tableLabel: 'All {c} deltas for module {s(m)}', headers: ['Delta ID','Module','Description','Priority','Status','Type'], rows: [{chr(10)}{mod_rows_js(m)}{chr(10)}    ] }}" for m,c in sorted(mod_d.items(), key=lambda x:-x[1]))},

  // ── bar-drill: Parking Lots by Status ─────────────────────────────────────
  {', '.join(f"'bar-plstat-{s(st).replace(' ','_').replace('-','_')}': {{ title: 'Parking Lots — {s(st)} ({c} items)', tableLabel: 'All PL items with status {s(st)}', headers: ['PL ID','Module','Workstream','Description','Priority','Type','Status'], rows: [{chr(10)}{pl_stat_rows_js('__cerrado__' if 'Cerrado' in st else st)}{chr(10)}    ] }}" for st,c in sorted(stat_p.items(), key=lambda x:-x[1]))},

  // ── Open Priority table: per-delta detail cards ───────────────────────────
  {', '.join(f"'delta-{s(r[0])}': {delta_detail_card_js(str(r[0] or '').strip())}" for r in open_p12 if r[0])},

  // ── Pending PL table: per-module pending detail cards ─────────────────────
  {_pending_mod_cards_js}
}};

const WS_CARDS = new Set(['ws-pp','ws-ba','ws-mmim','ws-co','ws-mmpur','ws-sd']);
const STATUS_COL = 6;

function barDrillStatusCol(cardId) {{
  // returns the column index that holds Status for filter-pills, or -1 if no pills
  if (WS_CARDS.has(cardId)) return 6;              // PL rows: col 6 = Status
  if (cardId === 'ws-sow') return 4;               // SOW rows: col 4 = Clasificación
  if (cardId.startsWith('bar-mod-')) return 4;      // delta rows: col 4 = Status
  if (cardId.startsWith('bar-type-')) return 3;     // delta rows: col 3 = Status
  if (cardId.startsWith('bar-plstat-')) return 6;   // PL rows: col 6 = Status
  if (cardId.startsWith('pl-pending-mod-')) return 9; // pending PL: col 9 = Status
  return -1;                                        // delta detail / no filter
}}
let currentCardId = null;
let currentRows = [];
let activeFilter = 'all';

function openModal(cardId) {{
  const data = CARD_DATA[cardId];
  if (!data) return;
  currentCardId = cardId;
  currentRows = data.rows;
  activeFilter = 'all';
  // wider modal for detail views and pending-PL tables
  const isDetail = cardId.startsWith('delta-') || cardId.startsWith('pl-pending-mod-') || cardId === 'ws-sow' || cardId === 'ws-sow-adicionales';
  document.getElementById('modal-box').style.maxWidth = isDetail ? '1060px' : '780px';
  document.getElementById('modal-title').textContent = cardId.startsWith('delta-')
    ? data.title
    : data.title + ' (' + data.rows.length + ' items)';
  document.getElementById('modal-table-label').textContent = data.tableLabel;
  // SOW card: inject "Ver Adicionales" button into header
  const existingBtn = document.getElementById('modal-sow-extra-btn');
  if (existingBtn) existingBtn.remove();
  if (cardId === 'ws-sow') {{
    const hdr = document.querySelector('.modal-header');
    const btn = document.createElement('button');
    btn.id = 'modal-sow-extra-btn';
    btn.textContent = '+ Ver Adicionales ({len(add_rows)})';
    btn.style.cssText = 'background:var(--sap-orange);color:white;border:none;border-radius:4px;padding:5px 12px;font-size:12px;font-weight:600;cursor:pointer;margin-right:8px;';
    btn.onclick = function() {{ openModal('ws-sow-adicionales'); }};
    document.getElementById('modal-close-btn').before(btn);
  }}
  const thead = document.getElementById('modal-thead');
  thead.innerHTML = '<tr>' + data.headers.map(h => '<th>' + h + '</th>').join('') + '</tr>';
  const filterBar = document.getElementById('modal-filter-bar');
  const stCol = barDrillStatusCol(cardId);
  if (stCol >= 0 && data.rows.length > 0) {{
    const statuses = [...new Set(data.rows.map(r => r[stCol]).filter(Boolean))].sort();
    const counts = {{}};
    statuses.forEach(s => {{ counts[s] = data.rows.filter(r => r[stCol] === s).length; }});
    const pillsEl = document.getElementById('modal-filter-pills');
    pillsEl.innerHTML =
      "<button class=\\"filter-pill active\\" data-status=\\"all\\" onclick=\\"setFilter('all')\\">All <span class=\\"pill-count\\">" + data.rows.length + "</span></button>" +
      statuses.map(s =>
        "<button class=\\"filter-pill\\" data-status=\\"" + s.replace(/"/g,'&quot;') + "\\" onclick=\\"setFilter(this.dataset.status)\\">" + s + " <span class=\\"pill-count\\">" + counts[s] + "</span></button>"
      ).join('');
    filterBar.style.display = 'flex';
  }} else {{
    filterBar.style.display = 'none';
  }}
  renderFilteredTable();
  const saved = localStorage.getItem('note_' + cardId) || '';
  const ta = document.getElementById('modal-notes');
  ta.value = saved;
  updateCounter(saved.length);
  document.getElementById('save-flash').classList.remove('show');
  document.getElementById('modal-backdrop').classList.add('open');
  document.body.style.overflow = 'hidden';
}}

function renderFilteredTable() {{
  const tbody = document.getElementById('modal-tbody');
  const countEl = document.getElementById('modal-count');
  const stCol = barDrillStatusCol(currentCardId);

  // Delta detail: key-value card — render with label column styled
  if (currentCardId && currentCardId.startsWith('delta-')) {{
    tbody.innerHTML = currentRows.map(row =>
      '<tr><td style="font-weight:700;width:160px;color:var(--sap-grey);white-space:nowrap">' + row[0] +
      '</td><td style="white-space:pre-wrap;word-break:break-word">' + row[1] + '</td></tr>'
    ).join('');
    if (countEl) countEl.textContent = '';
    return;
  }}

  if (activeFilter === 'all') {{
    if (stCol >= 0) {{
      const groups = {{}};
      currentRows.forEach(r => {{
        const st = r[stCol] || '—';
        if (!groups[st]) groups[st] = [];
        groups[st].push(r);
      }});
      const sorted = Object.keys(groups).sort();
      let html = '';
      sorted.forEach(st => {{
        const c = statusColor(st);
        const colspan = currentRows[0] ? currentRows[0].length : 7;
        html += '<tr><td colspan="' + colspan + '" style="background:' + c.bg + ';color:' + c.fg + ';font-weight:700;font-size:11px;text-transform:uppercase;letter-spacing:0.5px;padding:6px 14px;">' + st + ' <span style="font-weight:400;opacity:0.8">(' + groups[st].length + ')</span></td></tr>';
        groups[st].forEach(row => {{ html += '<tr>' + row.map((cell, i) => {{
          if (currentCardId === 'ws-sow' && i === 4) return '<td>' + sowClsTag(cell) + '</td>';
          return '<td>' + cell + '</td>';
        }}).join('') + '</tr>'; }});
      }});
      tbody.innerHTML = html;
    }} else {{
      tbody.innerHTML = currentRows.map(row => '<tr>' + row.map(cell => '<td>' + cell + '</td>').join('') + '</tr>').join('');
    }}
    if (countEl) countEl.textContent = currentRows.length + ' items';
  }} else {{
    const filtered = stCol >= 0 ? currentRows.filter(r => r[stCol] === activeFilter) : currentRows;
    tbody.innerHTML = filtered.map(row => '<tr>' + row.map((cell, i) => {{
      if (currentCardId === 'ws-sow' && i === 4) return '<td>' + sowClsTag(cell) + '</td>';
      return '<td>' + cell + '</td>';
    }}).join('') + '</tr>').join('');
    if (countEl) countEl.textContent = filtered.length + ' of ' + currentRows.length + ' items';
  }}
}}

function statusColor(st) {{
  if (st.startsWith('Cerrado')) return {{bg:'#E6F4EE',fg:'#107E3E'}};
  if (st === 'Pendiente Cliente') return {{bg:'#FCEAEA',fg:'#BB0000'}};
  if (st === 'Pendiente SAP') return {{bg:'#FEF3E2',fg:'#E76500'}};
  if (st === 'Aprobado') return {{bg:'#E8F3FF',fg:'#0070F2'}};
  if (st.includes('No cumplido')) return {{bg:'#FCEAEA',fg:'#BB0000'}};
  if (st === 'Parcial') return {{bg:'#FEF3E2',fg:'#E76500'}};
  if (st === 'Cumplido') return {{bg:'#E6F4EE',fg:'#107E3E'}};
  return {{bg:'#F5F6F7',fg:'#6A6D70'}};
}}

function sowClsTag(val) {{
  if (!val) return '—';
  if (val.includes('No cumplido')) return '<span class="tag tag-red">' + val + '</span>';
  if (val === 'Parcial') return '<span class="tag tag-orange">' + val + '</span>';
  if (val === 'Cumplido') return '<span class="tag tag-green">' + val + '</span>';
  return '<span class="tag tag-grey">' + val + '</span>';
}}

function setFilter(status) {{
  activeFilter = status;
  document.querySelectorAll('#modal-filter-pills .filter-pill').forEach(btn => {{
    btn.classList.toggle('active', btn.dataset.status === status);
  }});
  renderFilteredTable();
}}

function closeModal() {{
  document.getElementById('modal-backdrop').classList.remove('open');
  document.body.style.overflow = '';
  currentCardId = null;
}}

function handleBackdropClick(e) {{
  if (e.target === document.getElementById('modal-backdrop')) closeModal();
}}

function updateCounter(len) {{
  const remaining = 500 - len;
  const el = document.getElementById('char-counter');
  el.textContent = remaining + ' character' + (remaining === 1 ? '' : 's') + ' remaining';
  el.classList.toggle('warn', remaining < 50);
}}

document.getElementById('modal-notes').addEventListener('input', function() {{
  updateCounter(this.value.length);
}});

function saveNote() {{
  if (!currentCardId) return;
  localStorage.setItem('note_' + currentCardId, document.getElementById('modal-notes').value);
  const flash = document.getElementById('save-flash');
  flash.classList.add('show');
  setTimeout(() => flash.classList.remove('show'), 2000);
}}

document.addEventListener('keydown', function(e) {{
  if (e.key === 'Escape') closeModal();
}});
</script>
</body>
</html>'''

with open(OUT, 'w', encoding='utf-8') as f:
    f.write(html)

print(f'✓ index.html rebuilt — {today}')
print(f'  Deltas: {total_d} total | {open_d} open | {closed_d} closed | {mand_d} mandatory')
print(f'  PLs:    {total_p} total | {pl_closed} closed ({pl_clos_pct}%) | {pl_pending} pending')
