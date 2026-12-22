#!/usr/bin/env python3
"""Build the MTS (medetomidine test strip) lot-testing dashboard (DRAFT).

Usage:
    python3 build_mts.py <responses.xlsx> <photos_dir> <output.html> [<hosted_photos_dir>]

Modeled on build_xts.py (see the wiki page Medetomidine-Dashboard-Plan for the
decisions behind it). Differences from XTS:

* Columns are found by their header text, not by fixed position, because the
  form is still being edited. The build stops with an error if a block does
  not have the expected number of columns (25 strips at each concentration,
  3 water blanks, 11 interferents at each of 2 levels).
* Two true-positive panels (500 and 1000 ng/mL racemic medetomidine HCl in DI
  water, 25 strips each), 3 water blanks, interferents at 2.0 mg/mL and, as a
  follow-up only, 0.2 mg/mL.
* Result cells are phrases such as "Positive (test line intensity = 0)" or
  "Negative (intensity 4-10)". Same scoring rule as XTS: no line (0) is
  detected, a faint line (1-3) is inconclusive, 4+ is missed/negative.
* Lots from the 2025 Harm Reduction Journal article (historical/
  mts_hrj_2025.json) are merged in as "published study" lots: their 2 mg/mL
  interference results (and detomidine at 0.2 mg/mL for three lots; nothing
  else was tested lower in the study) plus, for the four lots sold as "Medetomidine", the
  racemic limits of detection (SI Table S1) turned into "all 3 replicates
  detected / not all detected" at 500 and 1000 ng/mL in DI water (PUBLISHED_CONDS). The article is
  the submitter. Racemic target only: nothing about pure D or L enantiomers
  (or the dexmedetomidine-strip LODs, which used pure dexmedetomidine) is used.
* Per lot, a "still to test" list: substances with no 2.0 mg/mL result, and
  substances that were positive or faint at 2.0 mg/mL with no 0.2 mg/mL result.

Columns 1 and 2 of the sheet hold the tester's email address and the form's
shared password. They are never read here.
"""
import json
import os
import re
import sys
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (
    cell_ref, report_unrecognized, contradictory_cells, report_contradictions,
    parse_xlsx_sheet, excel_serial_to_dt, fix_numeric_id, split_claude_notes,
    build_photos_by_lot, inject_into_template,
    reconcile_photo_counts, DASHBOARD_VERSION, HOSTED_PHOTO_SUBDIR,
)

# Panel order follows the form.
SUBSTANCES = ['CAFFEINE', 'DIPHEN', 'DETOM', 'KETA', 'LEVAM', 'LIDO', 'METH', 'PROMETH', 'QUININE', 'ROMI', 'TIZA']
SUB_LABEL = {
    'CAFFEINE': 'Caffeine', 'DIPHEN': 'Diphenhydramine', 'DETOM': 'Detomidine', 'KETA': 'Ketamine',
    'LEVAM': 'Levamisole', 'LIDO': 'Lidocaine', 'METH': 'Methamphetamine', 'PROMETH': 'Promethazine',
    'QUININE': 'Quinine', 'ROMI': 'Romifidine', 'TIZA': 'Tizanidine',
}
# Names used in the 2025 article's Table 2 for the substances that are also in this panel.
PUBLISHED_NAME_TO_CODE = {
    'Diphenhydramine': 'DIPHEN', 'Detomidine': 'DETOM', 'Ketamine': 'KETA', 'Levamisole': 'LEVAM',
    'Lidocaine': 'LIDO', 'Promethazine HCl': 'PROMETH', 'Romifidine HCl': 'ROMI', 'Tizanidine HCl': 'TIZA',
    'Methamphetamine': 'METH', 'Caffeine': 'CAFFEINE', 'Quinine': 'QUININE',
}
LEVEL_MG = {'HI': 2.0, 'LO': 0.2}
LEVELS = ('HI', 'LO')
TP_KEYS = ('500_di', '1000_di')
TP_CONC = {'500_di': 500, '1000_di': 1000}
N_STRIPS = 25
# Published-study detection conditions, matching the dashboard's own panels (DI water only): (key, label,
# concentration ng/mL). A lot reads positive in all 3 replicates at a concentration at or above its LOD.
# 500 ng/mL was only tested for some lots (see racemic_500_tested_in_figure_2 in the historical JSON).
PUBLISHED_CONDS = [('500_di', '500 ng/mL in DI water', 500), ('1000_di', '1000 ng/mL in DI water', 1000)]
PUBLISHED_REPLICATES = 3
N_BLANKS = 3
HISTORICAL_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'historical', 'mts_hrj_2025.json')


def lotkey(brand, lot):
    lot = fix_numeric_id(lot.strip())
    return f"{brand.strip()}||{lot.upper().replace(' ', '')}"


def find_columns(header):
    """Map the form's header row to column indexes by label text."""
    def first(prefix):
        for i, h in enumerate(header):
            if h.strip().lower().startswith(prefix.lower()):
                return i
        raise RuntimeError(f'MTS sheet has no column starting with "{prefix}"')

    cols = dict(
        ts=0, name=first('Your Name'), affiliation=first('Your affiliation'), brand=first('Brand'),
        lot=first('Lot Number'), expiration=first('Expiration Date'), source=first('How did you get'),
        notes=first('Any other notes'),
        photos_packaging=first('Upload a photo of the front and back'),
        photos_500=first('Upload a photo showing the 500 ng/mL'),
        photos_1000=first('Upload a photo showing the 1000 ng/mL'),
        photos_interf=first('Upload a photo showing the DI water'),
    )
    tp = {k: [] for k in TP_KEYS}
    tn = []
    interf = {lvl: {} for lvl in LEVELS}
    for i, h in enumerate(header):
        m = re.match(r'True positive:.*?\bin the (\d+) ng/mL', h)
        if m:
            key = f'{m.group(1)}_di'
            if key not in tp:
                raise RuntimeError(f'unexpected true-positive concentration {m.group(1)} ng/mL in column {i}')
            tp[key].append(i)
            continue
        if h.startswith('True negative:'):
            tn.append(i)
            continue
        m = re.match(r'Interferences at ([\d.]+) mg/mL.*\[\*?(\w+) [\d.]+ mg/mL\]', h)
        if m:
            mg, code = float(m.group(1)), m.group(2)
            lvl = {2.0: 'HI', 0.2: 'LO'}.get(mg)
            if lvl is None:
                raise RuntimeError(f'unexpected interference level {mg} mg/mL in column {i}')
            if code not in SUB_LABEL:
                raise RuntimeError(f'unexpected interferent code {code} in column {i}: add it to SUBSTANCES/SUB_LABEL')
            interf[lvl][code] = i
    for key in TP_KEYS:
        if len(tp[key]) != N_STRIPS:
            raise RuntimeError(f'{key}: expected {N_STRIPS} strip columns, found {len(tp[key])}')
    if len(tn) != N_BLANKS:
        raise RuntimeError(f'expected {N_BLANKS} water blank columns, found {len(tn)}')
    for lvl in LEVELS:
        missing = [s for s in SUBSTANCES if s not in interf[lvl]]
        if missing:
            raise RuntimeError(f'interferents missing at {LEVEL_MG[lvl]} mg/mL: {missing}')
    cols.update(tp=tp, tn=tn, interf=interf)
    return cols


_UNRECOGNIZED = set()


def parse_result(cell):
    """Classify one result cell.

    "Positive (test line intensity = 0)" -> positive (no line), reads positive.
    "Negative (intensity 4-10)"          -> intensity 4, reads negative.
    "... (intensity 1-3)" or similar     -> faint line, reads positive (inconclusive).
    "Negative" with no number            -> clear negative.
    "Invalid"                            -> invalid. "Did not run" or blank -> None.
    A range uses its lowest number, the most conservative reading (as in XTS).
    """
    v = (cell or '').strip()
    low = v.lower()
    if v == '' or low.startswith('did not') or low.startswith('negative at'):
        return None
    if low.startswith('invalid'):
        return {'kind': 'invalid', 'min_intensity': None, 'reads_positive': None}
    nums = [int(n) for n in re.findall(r'\d+', v)]
    if nums:
        min_i = min(nums)
        if min_i == 0:
            return {'kind': 'positive', 'min_intensity': 0, 'reads_positive': True}
        return {'kind': 'intensity', 'min_intensity': min_i, 'reads_positive': min_i <= 3}
    if low.startswith('positive'):
        return {'kind': 'positive', 'min_intensity': 0, 'reads_positive': True}
    if low.startswith('negative'):
        return {'kind': 'negative', 'min_intensity': None, 'reads_positive': False}
    _UNRECOGNIZED.add(v)
    return {'kind': 'unrecognized', 'min_intensity': None, 'reads_positive': None}


def panel_stats(row, cols):
    """Returns (run, pos, clean_pos): clean_pos counts no-line positives, pos also counts faint lines."""
    run = pos = clean_pos = 0
    for c in cols:
        r = parse_result(row[c])
        if r is None or r['kind'] in ('invalid', 'unrecognized'):
            continue
        run += 1
        if r['reads_positive']:
            pos += 1
            if r['kind'] == 'positive':
                clean_pos += 1
    return run, pos, clean_pos


def photo_list(cell, kind):
    return [{'url': u.strip(), 'kind': kind} for u in (cell or '').split(',') if u.strip()]


def parse_records(header, rows):
    C = find_columns(header)
    records = []
    for r in rows:
        r = list(r) + [''] * (len(header) - len(r))
        dt = excel_serial_to_dt(r[C['ts']])
        if not r[C['brand']].strip() or not r[C['lot']].strip() or dt is None:
            continue
        photos = (photo_list(r[C['photos_packaging']], 'packaging')
                  + photo_list(r[C['photos_500']], 'strip') + photo_list(r[C['photos_1000']], 'strip')
                  + photo_list(r[C['photos_interf']], 'strip'))
        interference = {sub: {lvl: r[C['interf'][lvl][sub]] for lvl in LEVELS} for sub in SUBSTANCES}
        tn_cells = [parse_result(r[c]) for c in C['tn']]
        records.append({
            'dt': dt, 'name': r[C['name']], 'affiliation': r[C['affiliation']],
            'brand': r[C['brand']], 'lot': fix_numeric_id(r[C['lot']]),
            'expiration_dt': excel_serial_to_dt(r[C['expiration']]),
            'source': r[C['source']], 'photos': photos,
            'tp_500_di': panel_stats(r, C['tp']['500_di']),
            'tp_1000_di': panel_stats(r, C['tp']['1000_di']),
            'tn_cells': tn_cells,
            'interference': interference,
            'notes': r[C['notes']],
        })
    return records


def parse_published_result(s):
    """'Neg-4' -> intensity 4 (negative); 'Pos' -> positive. Same scoring as the form."""
    s = (s or '').strip()
    if s.lower().startswith('pos'):  # 'Pos' or 'Pos-0'
        return {'kind': 'positive', 'min_intensity': 0, 'reads_positive': True}
    m = re.match(r'neg-(\d+)', s, re.I)
    if m:
        n = int(m.group(1))
        return {'kind': 'intensity', 'min_intensity': n, 'reads_positive': n <= 3}
    return None


def load_published():
    """Lots and 2 mg/mL interference results from the 2025 article (racemic panel substances only)."""
    if not os.path.exists(HISTORICAL_JSON):
        return []
    d = json.load(open(HISTORICAL_JSON))
    by_lot = {l['lot']: l for l in d['lots']}
    lods = d.get('racemic_lod_si_table_s1', {})
    tested_500 = set(d.get('racemic_500_tested_in_figure_2', {}).get('lots', []))
    detom_low = d.get('detomidine_lower_concentrations_si_table_s2', {}).get('lots', {})
    out = {lot: dict(lot=lot, brand=l['brand'], expiration=l['expiration'], citation=l['submitter'], results={},
                     lod=lods.get(lot), tested_500=lot in tested_500,
                     results_lo={'DETOM': parse_published_result(detom_low[lot]['0.2'])} if lot in detom_low else {})
           for lot, l in by_lot.items()}
    for row in d['interference_2mg_per_ml']:
        code = PUBLISHED_NAME_TO_CODE.get(row['substance'])
        if not code:
            continue  # water, and substances not in this panel
        for lot, val in row['results'].items():
            res = parse_published_result(val)
            if res and lot in out:
                out[lot]['results'][code] = res
    return list(out.values())


def published_detection(lod, tested_500):
    """List of {key, label, n, status, lod} for the published racemic detection conditions, or [] if the lot
    has no racemic LOD. status: 'all' (LOD at or below the concentration, so all 3 replicates positive),
    'not_all' (LOD above it, so not all 3 positive) or 'not_reported' (500 ng/mL for a lot with no 500 ng/mL
    point in Figure 2)."""
    if not lod:
        return []
    out = []
    for key, label, conc in PUBLISHED_CONDS:
        if conc == 500 and not tested_500:
            status = 'not_reported'
        else:
            status = 'all' if lod['di_water'] <= conc else 'not_all'
        out.append({'key': key, 'label': label, 'n': PUBLISHED_REPLICATES, 'status': status, 'lod': lod['di_water']})
    return out


def fmt_mdy(d):
    return d.strftime('%-m/%-d/%Y')


def new_sub_stat():
    return {'run': 0, 'hits': 0, 'faint_hits': 0, 'min_mg': None, 'min_intensity': None,
            'by_level': {'HI': {'run': 0, 'hits': 0}, 'LO': {'run': 0, 'hits': 0}}}


def add_interference(st, level, res):
    if res is None or res['kind'] in ('invalid', 'unrecognized'):
        return None
    st['run'] += 1
    st['by_level'][level]['run'] += 1
    if not res['reads_positive']:
        return None
    st['hits'] += 1
    st['by_level'][level]['hits'] += 1
    mg = LEVEL_MG[level]
    if st['min_mg'] is None or mg < st['min_mg']:
        st['min_mg'] = mg
    # a hit read from a 1-3 intensity (not a no-line positive) is a faint test line
    if res['kind'] == 'intensity':
        st['faint_hits'] += 1
    if res['min_intensity'] is not None and (st['min_intensity'] is None or res['min_intensity'] < st['min_intensity']):
        st['min_intensity'] = res['min_intensity']
    return mg


def build_dashboard_data(records, published=()):
    lots = defaultdict(lambda: {
        'brand': '', 'lot': '', 'expirations': set(), 'submissions': [], 'testers': set(), 'photos': [],
        'tp': {k: [0, 0, 0] for k in TP_KEYS}, 'tn_run': 0, 'tn_pos': 0,
        'sub_stats': defaultdict(new_sub_stat), 'citation': None,
    })
    sub_rows = []
    for idx, r in enumerate(records):
        L = lots[lotkey(r['brand'], r['lot'])]
        L['brand'] = r['brand'].strip()
        L['lot'] = fix_numeric_id(r['lot'].strip())
        if r['expiration_dt']:
            L['expirations'].add(r['expiration_dt'].date())
        L['submissions'].append(r['dt'])
        L['testers'].add(r['name'])
        L['photos'].extend(r['photos'])
        for key in TP_KEYS:
            run, pos, clean_pos = r[f'tp_{key}']
            L['tp'][key][0] += run
            L['tp'][key][1] += pos
            L['tp'][key][2] += clean_pos
        tn_run = tn_pos = 0
        for res in r['tn_cells']:
            if res and res['kind'] not in ('invalid', 'unrecognized'):
                tn_run += 1
                tn_pos += 1 if res['reads_positive'] else 0
        L['tn_run'] += tn_run
        L['tn_pos'] += tn_pos
        row_flags = []
        for sub in SUBSTANCES:
            for level in LEVELS:
                mg = add_interference(L['sub_stats'][sub], level, parse_result(r['interference'][sub][level]))
                if mg is not None:
                    row_flags.append(f'{sub}@{mg}')
        post_exp = bool(r['expiration_dt'] and r['dt'].date() > r['expiration_dt'].date())
        claude_notes, plain_notes = split_claude_notes(r['notes'])
        sub_rows.append({
            'id': idx, 'timestamp': r['dt'].strftime('%-m/%-d/%Y %H:%M:%S'), 'ts_sort': r['dt'].isoformat(),
            'tester': r['name'], 'affiliation': r['affiliation'],
            'brand': r['brand'], 'lot': fix_numeric_id(r['lot']),
            'expiration': fmt_mdy(r['expiration_dt']) if r['expiration_dt'] else None,
            'post_exp': post_exp,
            'tp_500_di': r['tp_500_di'], 'tp_1000_di': r['tp_1000_di'],
            'tn_water': [tn_run, tn_pos], 'interferents_flagged': row_flags,
            'n_photos': len(r['photos']), 'first_photo': r['photos'][0]['url'] if r['photos'] else None,
            'notes': r['notes'], 'source': r['source'],
            'claude_notes': claude_notes, 'plain_notes': plain_notes[0] if plain_notes else '',
        })

    # Published lots: merged into a form lot with the same lot number (the form's brand wins),
    # otherwise added as their own "published study" lot.
    by_lot_number = defaultdict(list)
    for k, L in lots.items():
        by_lot_number[L['lot'].upper().replace(' ', '')].append(L)
    published_lots = []
    for p in published:
        targets = by_lot_number.get(p['lot'].upper().replace(' ', ''))
        if targets:
            L = targets[0]
            L['citation'] = p['citation']
            L['pub_lod'], L['pub_tested_500'] = p.get('lod'), p.get('tested_500')
        else:
            L = {
                'brand': p['brand'], 'lot': p['lot'], 'expirations': set(), 'submissions': [], 'testers': set(),
                'photos': [], 'tp': {k: [0, 0, 0] for k in TP_KEYS}, 'tn_run': 0, 'tn_pos': 0,
                'sub_stats': defaultdict(new_sub_stat), 'citation': p['citation'], 'pub_lod': p.get('lod'),
                'pub_tested_500': p.get('tested_500'),
            }
            if p['expiration']:
                y, m, d = (int(x) for x in p['expiration'].split('-'))
                from datetime import date
                L['expirations'].add(date(y, m, d))
            published_lots.append(L)
        for sub, res in p['results'].items():
            add_interference(L['sub_stats'][sub], 'HI', res)
        # Detomidine was also tested at lower concentrations on three lots (SI Table S2); 0.2 mg/mL matches our follow-up level.
        for sub, res in p.get('results_lo', {}).items():
            add_interference(L['sub_stats'][sub], 'LO', res)

    def lot_record(L, is_published_only):
        dates = L['submissions']
        interferents = []
        for sub, st in L['sub_stats'].items():
            if st['hits'] > 0:
                interferents.append({'substance': sub, 'label': SUB_LABEL[sub], 'min_mg_ml': st['min_mg'],
                                     'min_intensity': st['min_intensity'], 'hits': st['hits'],
                                     'faint_hits': st['faint_hits'], 'run': st['run']})
        interferents.sort(key=lambda x: x['min_mg_ml'])
        matrix = {sub: {'run': L['sub_stats'][sub]['run'], 'hits': L['sub_stats'][sub]['hits'],
                        'faint_hits': L['sub_stats'][sub]['faint_hits'], 'min_mg': L['sub_stats'][sub]['min_mg'],
                        'min_intensity': L['sub_stats'][sub]['min_intensity'],
                        'by_level': L['sub_stats'][sub]['by_level']} for sub in SUBSTANCES}
        # "Still to test" (decision 4 in the wiki plan): no 2.0 mg/mL result at all, or positive/faint at
        # 2.0 mg/mL with no 0.2 mg/mL result. A clean 2.0 result needs no 0.2 follow-up.
        untested, followup = [], []
        if not is_published_only:
            for sub in SUBSTANCES:
                bl = matrix[sub]['by_level']
                if bl['HI']['run'] == 0:
                    untested.append(SUB_LABEL[sub])
                elif bl['HI']['hits'] > 0 and bl['LO']['run'] == 0:
                    followup.append(SUB_LABEL[sub])

        def rate(pair):
            return round(100 * pair[1] / pair[0], 1) if pair[0] else None

        clarity_run = sum(L['tp'][k][0] for k in L['tp'])
        clarity_clean = sum(L['tp'][k][2] for k in L['tp'])
        out = {
            'brand': L['brand'], 'lot': L['lot'], 'published': is_published_only, 'citation': L['citation'],
            'expirations': [fmt_mdy(d) for d in sorted(L['expirations'])],
            'n_submissions': len(dates), 'testers': sorted(L['testers']),
            'first_submitted': min(dates).strftime('%Y-%m-%d') if dates else None,
            'last_submitted': max(dates).strftime('%Y-%m-%d') if dates else None,
            'still_untested': untested, 'still_followup': followup,
            'published_detection': published_detection(L.get('pub_lod'), L.get('pub_tested_500')),
        }
        for k in TP_KEYS:
            out[f'tp_{k}_run'] = L['tp'][k][0]
            out[f'tp_{k}_pos'] = L['tp'][k][1]
            out[f'tp_{k}_rate'] = rate(L['tp'][k])
            # Three-way split: clear = no test line, faint = line of intensity 1-3 (inconclusive),
            # miss = line of intensity 4+.
            out[f'tp_{k}_clear'] = L['tp'][k][2]
            out[f'tp_{k}_faint'] = L['tp'][k][1] - L['tp'][k][2]
            out[f'tp_{k}_miss'] = L['tp'][k][0] - L['tp'][k][1]
        out.update({
            'clarity_run': clarity_run, 'clarity_clean': clarity_clean,
            'clarity_rate': round(100 * clarity_clean / clarity_run, 1) if clarity_run else None,
            'tn_run': L['tn_run'], 'tn_pos': L['tn_pos'],
            'tn_specificity_rate': round(100 * (L['tn_run'] - L['tn_pos']) / L['tn_run'], 1) if L['tn_run'] else None,
            'interferents': interferents, 'matrix': matrix,
            'n_photos': len(L['photos']), 'first_photo': L['photos'][0]['url'] if L['photos'] else None,
            'n_photos_packaging': sum(1 for p in L['photos'] if p['kind'] == 'packaging'),
            'n_photos_strip': sum(1 for p in L['photos'] if p['kind'] == 'strip'),
        })
        return out

    lot_out = [lot_record(L, False) for L in lots.values()] + [lot_record(L, True) for L in published_lots]
    lot_out.sort(key=lambda x: (x['published'], x['tp_500_di_rate'] if x['tp_500_di_rate'] is not None else 999))
    sub_rows.sort(key=lambda s: s['ts_sort'], reverse=True)
    for i, s in enumerate(sub_rows):
        s['id'] = i

    form_lots = [l for l in lot_out if not l['published']]

    def split(key):
        c = sum(l[f'tp_{key}_clear'] for l in form_lots)
        f = sum(l[f'tp_{key}_faint'] for l in form_lots)
        m = sum(l[f'tp_{key}_miss'] for l in form_lots)
        return [c, f, m, c + f + m]

    tn_run_total = sum(l['tn_run'] for l in form_lots)
    tn_pos_total = sum(l['tn_pos'] for l in form_lots)
    dts = [r['dt'] for r in records]
    overall = {
        'pooled_500_di_split': split('500_di'), 'pooled_1000_di_split': split('1000_di'),
        'n_lots': len(lot_out), 'n_lots_published': len(lot_out) - len(form_lots),
        'n_submissions': len(records), 'n_testers': len(set(r['name'] for r in records)),
        'pooled_water_specificity': round(100 * (tn_run_total - tn_pos_total) / tn_run_total, 1) if tn_run_total else None,
        'tn_run': tn_run_total, 'tn_pos': tn_pos_total,
        'date_range': [min(dts).strftime('%b %-d, %Y'), max(dts).strftime('%b %-d, %Y')] if dts else ['—', '—'],
        'substances': [{'code': s, 'label': SUB_LABEL[s]} for s in SUBSTANCES],
    }
    return {'dashboard_version': DASHBOARD_VERSION, 'overall': overall, 'lots': lot_out, 'submissions': sub_rows}


def contradictions(header, rows):
    """Interference answers within one row that cannot both be right, as (cell, lot, explanation)."""
    C = find_columns(header)
    out = []
    for row in rows:
        r = list(row) + [''] * (len(header) - len(row))
        if not r[C['brand']].strip() or not r[C['lot']].strip() or excel_serial_to_dt(r[C['ts']]) is None:
            continue
        for sub in SUBSTANCES:
            cols = [(LEVEL_MG[level], C['interf'][level][sub]) for level in ('HI', 'LO')]
            out += [(cell, r[C['lot']], why) for cell, why in contradictory_cells(r, row.number, cols, parse_result)]
    return out


def unrecognized_cells(header, rows):
    """Every result cell the build cannot understand, as (cell, lot, text)."""
    C = find_columns(header)
    result_cols = [c for cols in C['tp'].values() for c in cols] + C['tn'] \
        + [c for by_sub in C['interf'].values() for c in by_sub.values()]
    out = []
    for row in rows:
        r = list(row) + [''] * (len(header) - len(row))
        if not r[C['brand']].strip() or not r[C['lot']].strip() or excel_serial_to_dt(r[C['ts']]) is None:
            continue
        out += [(cell_ref(c, row.number), r[C['lot']], r[c]) for c in sorted(result_cols)
                if (parse_result(r[c]) or {}).get('kind') == 'unrecognized']
    return out


def main():
    if len(sys.argv) not in (4, 5):
        print(__doc__)
        sys.exit(1)
    xlsx_path, photos_dir, out_path = sys.argv[1:4]
    hosted_dir = sys.argv[4] if len(sys.argv) == 5 else os.path.join(os.path.dirname(os.path.abspath(out_path)), HOSTED_PHOTO_SUBDIR)
    template_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates', 'mts_template.html')

    header, rows = parse_xlsx_sheet(xlsx_path)
    records = parse_records(header, rows)
    print(f'parsed {len(records)} records')
    C = find_columns(header)
    print('photo columns (must match --photo-column in the workflow):', [C['photos_packaging'], C['photos_500'], C['photos_1000'], C['photos_interf']])
    report_unrecognized('Medetomidine', unrecognized_cells(header, rows))
    report_contradictions('Medetomidine', contradictions(header, rows))

    dashboard_data = build_dashboard_data(records, load_published())
    photos_by_lot = build_photos_by_lot(records, photos_dir, hosted_dir, lotkey)
    reconcile_photo_counts(dashboard_data, photos_by_lot, lotkey)
    print(f'lots: {len(dashboard_data["lots"])} ({dashboard_data["overall"]["n_lots_published"]} published-study only)  '
          f'photos matched to {len(photos_by_lot)} lots')

    template_html = open(template_path).read()
    html = inject_into_template(template_html, dashboard_data, photos_by_lot)
    with open(out_path, 'w') as f:
        f.write(html)
    print(f'wrote {out_path} ({len(html)} bytes)')


if __name__ == '__main__':
    main()
