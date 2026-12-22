#!/usr/bin/env python3
"""Build the XTS (xylazine test strip) lot-testing dashboard.

Usage:
    python3 build_xts.py <responses.xlsx> <photos_dir> <output.html> [<hosted_photos_dir>]

Reads the responses to the 2026 "Xylazine Lot Characteristics" form (sheet
1tNFIoefrNyWtAOhKNQEQJYEibgKOS5oxHGzYBnxPKZw). The previous (2025) form, which
this script was originally written for, is in git history (last version: commit
28b5118 and earlier). Differences from that form:

* Columns are found by their header text, not by fixed position (as in
  build_mts.py). The build stops with an error if a block has the wrong number
  of columns: 25 strips in each of the three true-positive panels (1000 ng/mL
  and 2500 ng/mL in DI water, 2500 ng/mL in tap water), 3 DI water blanks, and
  10 interferents at 2.0, 0.7 and 0.2 mg/mL.
* The panel is 10 interferents (MDMA was dropped; it never interfered).
* The 0.7 and 0.2 mg/mL questions may be answered "Negative at 2.0 mg/mL" when
  the 2.0 mg/mL strip was a clear negative; that means the lower levels were
  skipped, so it counts as not run (never as a tested negative).
* Result cells are phrases such as "Positive (test line intensity = 0)",
  "Negative (intensity 4-10)" or "Faint test line (intensity = 1, 2, or 3)".
  Scoring is unchanged: no line (0) is detected, a faint line (1-3) is
  inconclusive and reads positive, 4+ is a miss / negative.
* Five strip-photo questions (one per panel, one for the water blanks plus the
  2.0 mg/mL interferents, one for the 0.7 / 0.2 mg/mL follow-ups) plus the
  packaging photo; photos from every one of them are kept.

Columns 1 and 2 of the sheet hold the tester's email address and the form's
shared password. They are never read here.

Each photo is also written, once, as a 1200 px JPEG to <hosted_photos_dir> (default:
photos/v1/ next to <output.html>) and the page embeds only a thumbnail plus that file's
name. A photo already present in <hosted_photos_dir> is reused and its original is not
needed. See common.prepare_photo. <photos_dir> holds the raw downloaded bytes of each
photo, named <drive_file_id>.<ext>; missing photos are skipped with a warning.
"""
import hashlib
import os
import re
import sys
from collections import defaultdict
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (
    parse_xlsx_sheet, excel_serial_to_dt, fix_numeric_id, split_claude_notes,
    build_photos_by_lot, inject_into_template,
    reconcile_photo_counts, DASHBOARD_VERSION, HOSTED_PHOTO_SUBDIR, cell_ref, report_unrecognized, contradictory_cells, report_contradictions,
)

# Panel order follows the form. The code for promethazine stays PREMETH (the page template and
# completion_rules.py key on it); the sheet itself writes PROMETH.
SUBSTANCES = ['APRACLONI', 'CETIRI', 'CLONI', 'DIPHEN', 'KETA', 'LIDO', 'METH', 'PREMETH', 'ROMI', 'TIZA']
SUB_LABEL = {
    'APRACLONI': 'Apraclonidine', 'CETIRI': 'Cetirizine', 'CLONI': 'Clonidine', 'DIPHEN': 'Diphenhydramine',
    'KETA': 'Ketamine', 'LIDO': 'Lidocaine', 'METH': 'Methamphetamine', 'PREMETH': 'Promethazine',
    'ROMI': 'Romifidine', 'TIZA': 'Tizanidine',
}
# First word of the form's substance label (upper case, no asterisk) -> code. Order matters: APRACLONIDINE
# must be tried before CLONIDINE.
LABEL_PREFIX_TO_CODE = [
    ('APRACLON', 'APRACLONI'), ('CETIR', 'CETIRI'), ('CLONI', 'CLONI'), ('DIPHEN', 'DIPHEN'), ('KETA', 'KETA'),
    ('LIDO', 'LIDO'), ('METH', 'METH'), ('PROMETH', 'PREMETH'), ('ROMI', 'ROMI'), ('TIZA', 'TIZA'),
]
LEVEL_MG = {'HI': 2.0, 'MED': 0.7, 'LO': 0.2}
LEVELS = ('HI', 'MED', 'LO')
TP_KEYS = ('2500_di', '2500_tap', '1000_di')
N_STRIPS = 25
N_BLANKS = 3


def substance_code(label):
    first = label.replace('*', '').strip().split()[0].upper()
    for prefix, code in LABEL_PREFIX_TO_CODE:
        if first.startswith(prefix):
            return code
    raise RuntimeError(f'unrecognized interferent "{label}": add it to SUBSTANCES / SUB_LABEL / LABEL_PREFIX_TO_CODE')


def find_columns(header):
    """Map the form's header row to column indexes by label text."""
    def first(prefix):
        for i, h in enumerate(header):
            if h.strip().lower().startswith(prefix.lower()):
                return i
        raise RuntimeError(f'XTS sheet has no column starting with "{prefix}"')

    cols = dict(
        ts=0, name=first('Your Name'), affiliation=first('Your affiliation'), brand=first('Brand'),
        lot=first('Lot Number'), expiration=first('Expiration Date'), source=first('How did you get'),
        notes=first('Any other notes'),
        photos_packaging=first('Upload a photo of the front and back'),
        photos_strips=[
            first('Upload a photo showing the 1000 ng'),
            first('Upload a photo showing the 2500 ng/mL xylazine in DI'),
            first('Upload a photo showing the 2500 ng/mL xylazine in tap'),
            first('Upload a photo of the 3 DI water'),
            first('Upload a photo showing any 0.7 and 0.2'),
        ],
    )
    tp = {k: [] for k in TP_KEYS}
    tn = []
    interf = {lvl: {} for lvl in LEVELS}
    for i, h in enumerate(header):
        h = re.sub(r'\s+', ' ', h)
        if h.startswith('True positive:'):
            m = re.search(r'in the (\d+) ng/mL xylazine HCl solution in (DI water|tap water)', h)
            if not m:
                raise RuntimeError(f'cannot tell which true-positive panel column {i} belongs to')
            key = f"{m.group(1)}_{'di' if m.group(2) == 'DI water' else 'tap'}"
            if key not in tp:
                raise RuntimeError(f'unexpected true-positive panel {key} in column {i}')
            tp[key].append(i)
        elif h.startswith('True negative:'):
            tn.append(i)
        elif h.startswith('Interferences at 2.0 mg/mL'):
            m = re.search(r'\[(.+?)\]\s*$', h)
            interf['HI'][substance_code(m.group(1))] = i
        elif h.startswith('Interferences at 0.7 and 0.2 mg/mL'):
            m = re.search(r'\[(.+?)\s*(0\.7|0\.2)\s*mg/mL\]\s*$', h)
            if not m:
                raise RuntimeError(f'cannot read the substance and level from column {i}')
            interf['MED' if m.group(2) == '0.7' else 'LO'][substance_code(m.group(1))] = i
    for key in TP_KEYS:
        if len(tp[key]) != N_STRIPS:
            raise RuntimeError(f'{key}: expected {N_STRIPS} strip columns, found {len(tp[key])}')
    if len(tn) != N_BLANKS:
        raise RuntimeError(f'expected {N_BLANKS} water blank columns, found {len(tn)}')
    for lvl in LEVELS:
        missing = [s for s in SUBSTANCES if s not in interf[lvl]]
        if missing:
            raise RuntimeError(f'interferents missing at {LEVEL_MG[lvl]} mg/mL: {missing}')
    # The test date is optional; the form timestamp is only when the results were typed in.
    tested = next((i for i, h in enumerate(header) if h.strip().lower() == 'date tested'), None)
    cols.update(tp=tp, tn=tn, interf=interf, tested=tested)
    return cols


def lotkey(brand, lot):
    lot = fix_numeric_id(lot.strip())
    return f"{brand.strip()}||{lot.upper().replace(' ', '')}"


_UNRECOGNIZED = set()


def parse_result(cell):
    """Classify one result cell.

    "Positive (test line intensity = 0)"        -> positive (no line), reads positive.
    "Faint test line (intensity = 1, 2, or 3)"  -> faint line, reads positive (inconclusive).
    "Faint test line" typed without a number    -> the same.
    "Negative (intensity 4-10)"                 -> intensity 4, reads negative.
    "Negative" with no number                   -> clear negative.
    "Invalid"                                   -> invalid.
    "Did not test" / "Did not run" / blank / "Negative at 2.0 mg/mL" -> None (not run; the last one is
        the follow-up answer meaning the 2.0 mg/mL strip was a clear negative, so 0.7 and 0.2 were skipped).
    A range or list uses its lowest number, the most conservative reading. Per lab guidance intensities
    of 1-3 are effectively unreadable in practice and are treated like a positive for detection and
    interference purposes."""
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
    if low.startswith('faint'):
        return {'kind': 'intensity', 'min_intensity': 1, 'reads_positive': True}
    if low.startswith('positive'):
        return {'kind': 'positive', 'min_intensity': 0, 'reads_positive': True}
    if low.startswith('negative'):
        return {'kind': 'negative', 'min_intensity': None, 'reads_positive': False}
    _UNRECOGNIZED.add(v)
    return {'kind': 'unrecognized', 'min_intensity': None, 'reads_positive': None}


def panel_stats(row, cols):
    """Returns (run, pos, clean_pos). clean_pos counts positives with no
    visible test line at all (kind='positive') as distinct from positives
    read via a faint 1-3 intensity line (kind='intensity') — the latter is
    a real detection by the lab's scoring convention, but a line a reader
    could plausibly miss in practice, so it's tracked separately for the
    "how clear was the read" signal (see lotFitForUse() in the template)."""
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


def parse_test_date(cell):
    """A 'Date tested' cell: an Excel date serial, or M/D/YYYY text. None if blank or unreadable."""
    text = str(cell or '').strip()
    if not text:
        return None
    dt = excel_serial_to_dt(text)
    if dt is None:
        try:
            dt = datetime.strptime(text, '%m/%d/%Y')
        except ValueError:
            return None
    return dt


def parse_records(header, rows):
    C = find_columns(header)
    records = []
    for r in rows:
        r = list(r) + [''] * (len(header) - len(r))
        dt = excel_serial_to_dt(r[C['ts']])
        if not r[C['brand']].strip() or not r[C['lot']].strip() or dt is None:
            continue
        photos = photo_list(r[C['photos_packaging']], 'packaging')
        for c in C['photos_strips']:
            photos += photo_list(r[c], 'strip')
        interference = {sub: {lvl: r[C['interf'][lvl][sub]] for lvl in LEVELS} for sub in SUBSTANCES}
        records.append({
            'dt': dt, 'test_dt': parse_test_date(r[C['tested']]) if C['tested'] is not None else None,
            'name': r[C['name']], 'affiliation': r[C['affiliation']],
            'brand': r[C['brand']], 'lot': fix_numeric_id(r[C['lot']]),
            'expiration_dt': excel_serial_to_dt(r[C['expiration']]),
            'source': r[C['source']], 'photos': photos,
            'tp_2500_di': panel_stats(r, C['tp']['2500_di']),
            'tp_2500_tap': panel_stats(r, C['tp']['2500_tap']),
            'tp_1000_di': panel_stats(r, C['tp']['1000_di']),
            'tn_cells': [parse_result(r[c]) for c in C['tn']],
            'interference': interference,
            'notes': r[C['notes']],
        })
    return records


def contradictions(header, rows):
    """Interference answers within one row that cannot both be right, as (cell, lot, explanation)."""
    C = find_columns(header)
    out = []
    for row in rows:
        r = list(row) + [''] * (len(header) - len(row))
        if not r[C['brand']].strip() or not r[C['lot']].strip() or excel_serial_to_dt(r[C['ts']]) is None:
            continue
        for sub in SUBSTANCES:
            cols = [(LEVEL_MG[level], C['interf'][level][sub]) for level in ('HI', 'MED', 'LO')]
            out += [(cell, r[C['lot']], why) for cell, why in contradictory_cells(r, row.number, cols, parse_result)]
    return out


def unrecognized_cells(header, rows):
    """Every result or test-date cell the build cannot understand, as (cell, lot, text)."""
    C = find_columns(header)
    result_cols = [c for cols in C['tp'].values() for c in cols] + C['tn'] \
        + [c for by_sub in C['interf'].values() for c in by_sub.values()]
    out = []
    for row in rows:
        r = list(row) + [''] * (len(header) - len(row))
        if not r[C['brand']].strip() or not r[C['lot']].strip() or excel_serial_to_dt(r[C['ts']]) is None:
            continue
        bad = [c for c in result_cols if (parse_result(r[c]) or {}).get('kind') == 'unrecognized']
        if C['tested'] is not None and r[C['tested']].strip() and parse_test_date(r[C['tested']]) is None:
            bad.append(C['tested'])
        out += [(cell_ref(c, row.number), r[C['lot']], r[c]) for c in sorted(bad)]
    return out


def build_dashboard_data(records):
    lots = defaultdict(lambda: {
        'test_dates': [],
        'brand': '', 'lot': '', 'expirations': set(), 'submissions': [], 'testers': set(), 'photos': [],
        'tp': {'2500_di': [0, 0, 0], '2500_tap': [0, 0, 0], '1000_di': [0, 0, 0]},
        'tn_run': 0, 'tn_pos': 0,
        'sub_stats': defaultdict(lambda: {
            'run': 0, 'hits': 0, 'faint_hits': 0, 'clear_hits': 0, 'clear_min_mg': None, 'faint_min_mg': None, 'min_mg': None, 'min_intensity': None,
            'by_level': {'HI': {'run': 0, 'hits': 0}, 'MED': {'run': 0, 'hits': 0}, 'LO': {'run': 0, 'hits': 0}},
        }),
    })
    sub_rows = []
    for idx, r in enumerate(records):
        k = lotkey(r['brand'], r['lot'])
        L = lots[k]
        L['brand'] = r['brand'].strip()
        L['lot'] = fix_numeric_id(r['lot'].strip())
        if r['expiration_dt']:
            L['expirations'].add(r['expiration_dt'].date())
        L['submissions'].append(r['dt'])
        L['testers'].add(r['name'])
        if r['photos']:
            L['photos'].extend(r['photos'])

        for key, panel in (('2500_di', 'tp_2500_di'), ('2500_tap', 'tp_2500_tap'), ('1000_di', 'tp_1000_di')):
            run, pos, clean_pos = r[panel]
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
            for level in ('HI', 'MED', 'LO'):
                res = parse_result(r['interference'][sub][level])
                if res is None or res['kind'] in ('invalid', 'unrecognized'):
                    continue
                st = L['sub_stats'][sub]
                st['run'] += 1
                st['by_level'][level]['run'] += 1
                # Three-way split, as for the xylazine reads: a clear false positive (no test line),
                # inconclusive (faint line, intensity 1-3), or negative.
                if res['reads_positive']:
                    kind = 'faint' if res['kind'] == 'intensity' and res['min_intensity'] >= 1 else 'clear'
                    mg_key = f'{kind}_min_mg'
                    st[f'{kind}_hits'] += 1
                    if st[mg_key] is None or LEVEL_MG[level] < st[mg_key]:
                        st[mg_key] = LEVEL_MG[level]
                if res['reads_positive']:
                    st['hits'] += 1
                    st['by_level'][level]['hits'] += 1
                    mg = LEVEL_MG[level]
                    if st['min_mg'] is None or mg < st['min_mg']:
                        st['min_mg'] = mg
                    if res['min_intensity'] is not None and (st['min_intensity'] is None or res['min_intensity'] < st['min_intensity']):
                        st['min_intensity'] = res['min_intensity']
                    row_flags.append(f"{sub}@{mg}")

        tested = r['test_dt'] or r['dt']
        L['test_dates'].append(tested)
        post_exp = bool(r['expiration_dt'] and tested.date() > r['expiration_dt'].date())
        claude_notes, plain_notes = split_claude_notes(r['notes'])
        sub_rows.append({
            'id': idx, 'timestamp': r['dt'].strftime('%-m/%-d/%Y %H:%M:%S'), 'ts_sort': tested.isoformat(),
            'date': tested.strftime('%-m/%-d/%Y'), 'date_is_submission': r['test_dt'] is None,
            'tester': r['name'], 'affiliation': r['affiliation'],
            'brand': r['brand'], 'lot': fix_numeric_id(r['lot']),
            'expiration': r['expiration_dt'].strftime('%-m/%-d/%Y') if r['expiration_dt'] else None,
            'post_exp': post_exp,
            'tp_2500_di': r['tp_2500_di'], 'tp_2500_tap': r['tp_2500_tap'], 'tp_1000_di': r['tp_1000_di'],
            'tn_water': [tn_run, tn_pos], 'interferents_flagged': row_flags,
            'n_photos': len(r['photos']), 'first_photo': r['photos'][0]['url'] if r['photos'] else None,
            'notes': r['notes'], 'source': r['source'],
            'claude_notes': claude_notes, 'plain_notes': plain_notes[0] if plain_notes else '',
        })

    lot_out = []
    for k, L in lots.items():
        dates = L['submissions']
        interferents = []
        for sub, st in L['sub_stats'].items():
            if st['hits'] > 0:
                interferents.append({'substance': sub, 'label': SUB_LABEL[sub], 'min_mg_ml': st['min_mg'], 'min_intensity': st['min_intensity'], 'hits': st['hits'], 'faint_hits': st['faint_hits'], 'clear_hits': st['clear_hits'], 'clear_min_mg': st['clear_min_mg'], 'faint_min_mg': st['faint_min_mg'], 'run': st['run']})
        interferents.sort(key=lambda x: x['min_mg_ml'])
        matrix = {
            sub: {
                'run': L['sub_stats'][sub]['run'], 'hits': L['sub_stats'][sub]['hits'], 'faint_hits': L['sub_stats'][sub]['faint_hits'],
                'clear_hits': L['sub_stats'][sub]['clear_hits'], 'clear_min_mg': L['sub_stats'][sub]['clear_min_mg'], 'faint_min_mg': L['sub_stats'][sub]['faint_min_mg'],
                'min_mg': L['sub_stats'][sub]['min_mg'], 'min_intensity': L['sub_stats'][sub]['min_intensity'],
                'by_level': L['sub_stats'][sub]['by_level'],
            }
            for sub in SUBSTANCES
        }

        def rate(pair):
            run, pos = pair[0], pair[1]
            return round(100 * pos / run, 1) if run else None

        clarity_run = sum(L['tp'][k][0] for k in L['tp'])
        clarity_clean = sum(L['tp'][k][2] for k in L['tp'])

        run_tn = L['tn_run']
        lot_out.append({
            'brand': L['brand'], 'lot': L['lot'],
            'expirations': [d.strftime('%-m/%-d/%Y') for d in sorted(L['expirations'])],
            'n_submissions': len(L['submissions']), 'testers': sorted(L['testers']),
            'first_submitted': min(dates).strftime('%Y-%m-%d'), 'last_submitted': max(dates).strftime('%Y-%m-%d'),
            'first_tested': min(L['test_dates']).strftime('%Y-%m-%d'), 'last_tested': max(L['test_dates']).strftime('%Y-%m-%d'),
            'tp_2500_di_run': L['tp']['2500_di'][0], 'tp_2500_di_pos': L['tp']['2500_di'][1], 'tp_2500_di_rate': rate(L['tp']['2500_di']),
            'tp_2500_tap_run': L['tp']['2500_tap'][0], 'tp_2500_tap_pos': L['tp']['2500_tap'][1], 'tp_2500_tap_rate': rate(L['tp']['2500_tap']),
            'tp_1000_di_run': L['tp']['1000_di'][0], 'tp_1000_di_pos': L['tp']['1000_di'][1], 'tp_1000_di_rate': rate(L['tp']['1000_di']),
            # Three-way split of each true-positive panel (legacy *_pos/*_rate above
            # still count a faint 1-3 line as detected; these fields do not):
            #   clear = flat "Positive" (no test line), faint = test line of
            #   intensity 1-3 (inconclusive), miss = test line of intensity 4+.
            **{f'tp_{k}_{part}': val
               for k in ('2500_di', '2500_tap', '1000_di')
               for part, val in (('clear', L['tp'][k][2]),
                                 ('faint', L['tp'][k][1] - L['tp'][k][2]),
                                 ('miss', L['tp'][k][0] - L['tp'][k][1]))},
            'clarity_run': clarity_run, 'clarity_clean': clarity_clean,
            'clarity_rate': round(100 * clarity_clean / clarity_run, 1) if clarity_run else None,
            'tn_run': run_tn, 'tn_pos': L['tn_pos'],
            'tn_specificity_rate': round(100 * (run_tn - L['tn_pos']) / run_tn, 1) if run_tn else None,
            'interferents': interferents, 'matrix': matrix,
            'n_photos': len(L['photos']), 'first_photo': L['photos'][0]['url'] if L['photos'] else None,
            'n_photos_packaging': sum(1 for p in L['photos'] if p['kind'] == 'packaging'),
            'n_photos_strip': sum(1 for p in L['photos'] if p['kind'] == 'strip'),
        })
    lot_out.sort(key=lambda x: (x['tp_2500_di_rate'] if x['tp_2500_di_rate'] is not None else 999))
    sub_rows.sort(key=lambda s: s['ts_sort'], reverse=True)
    for i, s in enumerate(sub_rows):
        s['id'] = i

    def pooled(key_run, key_pos):
        run = sum(l[key_run] for l in lot_out)
        pos = sum(l[key_pos] for l in lot_out)
        return (round(100 * pos / run, 1) if run else None), run, pos

    di_rate, di_run, di_pos = pooled('tp_2500_di_run', 'tp_2500_di_pos')
    tap_rate, tap_run, tap_pos = pooled('tp_2500_tap_run', 'tp_2500_tap_pos')
    low_rate, low_run, low_pos = pooled('tp_1000_di_run', 'tp_1000_di_pos')
    tn_run_total = sum(l['tn_run'] for l in lot_out)
    tn_pos_total = sum(l['tn_pos'] for l in lot_out)
    dts = [r['test_dt'] or r['dt'] for r in records]

    def split(key):
        # [clear, faint, miss, run] pooled across lots
        c = sum(l[f'tp_{key}_clear'] for l in lot_out)
        f = sum(l[f'tp_{key}_faint'] for l in lot_out)
        m = sum(l[f'tp_{key}_miss'] for l in lot_out)
        return [c, f, m, c + f + m]

    overall = {
        'pooled_2500_di_split': split('2500_di'), 'pooled_2500_tap_split': split('2500_tap'),
        'pooled_1000_di_split': split('1000_di'),
        'n_lots': len(lot_out), 'n_submissions': len(records), 'n_testers': len(set(r['name'] for r in records)),
        'pooled_2500_di_rate': di_rate, 'pooled_2500_tap_rate': tap_rate, 'pooled_1000_di_rate': low_rate,
        'pooled_2500_di_n': [di_pos, di_run], 'pooled_2500_tap_n': [tap_pos, tap_run], 'pooled_1000_di_n': [low_pos, low_run],
        'pooled_water_specificity': round(100 * (tn_run_total - tn_pos_total) / tn_run_total, 1) if tn_run_total else None,
        'tn_run': tn_run_total, 'tn_pos': tn_pos_total,
        'date_range': [min(dts).strftime('%b %-d, %Y'), max(dts).strftime('%b %-d, %Y')],
        'substances': [{'code': s, 'label': SUB_LABEL[s]} for s in SUBSTANCES],
    }
    return {'dashboard_version': DASHBOARD_VERSION, 'overall': overall, 'lots': lot_out, 'submissions': sub_rows}


def main():
    if len(sys.argv) not in (4, 5):
        print(__doc__)
        sys.exit(1)
    xlsx_path, photos_dir, out_path = sys.argv[1:4]
    hosted_dir = sys.argv[4] if len(sys.argv) == 5 else os.path.join(os.path.dirname(os.path.abspath(out_path)), HOSTED_PHOTO_SUBDIR)
    template_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates', 'xts_template.html')

    header, rows = parse_xlsx_sheet(xlsx_path)
    records = parse_records(header, rows)
    print(f'parsed {len(records)} records')
    report_unrecognized('Xylazine', unrecognized_cells(header, rows))
    report_contradictions('Xylazine', contradictions(header, rows))

    dashboard_data = build_dashboard_data(records)
    photos_by_lot = build_photos_by_lot(records, photos_dir, hosted_dir, lotkey)
    reconcile_photo_counts(dashboard_data, photos_by_lot, lotkey)
    print(f'lots: {len(dashboard_data["lots"])}  photos matched to {len(photos_by_lot)} lots')

    template_html = open(template_path).read()
    html = inject_into_template(template_html, dashboard_data, photos_by_lot)
    with open(out_path, 'w') as f:
        f.write(html)
    print(f'wrote {out_path} ({len(html)} bytes)')


if __name__ == '__main__':
    main()
