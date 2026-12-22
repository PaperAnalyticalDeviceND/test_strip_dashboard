#!/usr/bin/env python3
"""Build the hub landing page (and the static methodology/limitations
deep-dive page) from already-built FTS/XTS/progress dashboards.

Usage:
    python3 build_hub.py <fts.html> <xts.html> <progress.html> \\
        <hub_template.html> <hub_output.html> \\
        <methodology_template.html> <methodology_output.html> \\
        [<data_use_template.html> <data_use_output.html>]

Reads each dashboard's embedded `const DATA = {...}` blob (the same JSON
build_fts.py/build_xts.py/build_progress.py inject into their own
templates) to pull live overall stats, so the hub's target cards never
drift from what the dashboards themselves say. Everything else on the hub
is static content from the template.

The methodology page has no dynamic stats of its own (it's pure
methodology/limitations text, split out of the hub 2026-09-05 so the
landing page reads less like a wall of text) -- it only shares the same
__HUB_VERSION_NOTE__ footer placeholder as the hub, for a consistent
"last updated" date across every page this script writes.
"""
import os
import re
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import extract_dashboard_data, DASHBOARD_VERSION, XTS_UNDER_CONSTRUCTION, XTS_DRAFT_PAGE


def extract_overall(dashboard_html_path):
    return extract_dashboard_data(dashboard_html_path)['overall']


def _xts_split(xts, key):
    split = xts.get(f'pooled_{key}_split')
    if not split or not split[3]:
        raise RuntimeError(f'xts.html has no pooled_{key}_split; rebuild xts.html with the three-part build_xts.py first')
    return split  # [clear, faint, miss, run]


def xts_clear_pct(xts, key):
    c, f, m, run = _xts_split(xts, key)
    return f"{100 * c / run:.0f}"


def xts_faint_pct(xts):
    parts = [_xts_split(xts, k) for k in ('2500_di', '2500_tap', '1000_di')]
    return f"{100 * sum(p[1] for p in parts) / sum(p[3] for p in parts):.0f}"


INTERFERENT_ALIAS = {'Diphenhydramine': 'diphenhydramine (Benadryl)'}


def _top_interferents(data, k):
    """Labels of the substances flagging the most lots, most-flagging first."""
    counts = {}
    for lot in data['lots']:
        for i in lot['interferents']:
            if i.get('clear_hits', 1) == 0:  # faint lines only: inconclusive, not a false positive
                continue
            counts[i['label']] = counts.get(i['label'], 0) + 1
    return [lab for lab, _ in sorted(counts.items(), key=lambda kv: -kv[1])[:k]], counts


def _join(names):
    return ', '.join(names[:-1]) + ' and ' + names[-1] if len(names) > 1 else names[0]


def _faint_photo():
    """The faint-line example photo already embedded in xts_template.html (INC_PHOTO),
    reused for the landing page's hover preview so there is one copy of the image."""
    m = re.search(r'const INC_PHOTO = "(data:image/[^"]+)"', open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates', 'xts_template.html'), encoding='utf-8').read())
    if not m:
        raise RuntimeError('could not find INC_PHOTO in xts_template.html')
    return m.group(1)


_XTS_BLOCK = re.compile(r'<!--XTS_LIVE-->(.*?)(?:<!--XTS_ELSE-->(.*?))?<!--XTS_END-->', re.S)


def resolve_xts_blocks(html, live):
    """Template markers <!--XTS_LIVE-->...<!--XTS_ELSE-->...<!--XTS_END--> keep the first part while the
    xylazine dashboard is live and the (optional) second part while it is under construction."""
    return _XTS_BLOCK.sub(lambda m: m.group(1) if live else (m.group(2) or ''), html)


def main():
    if len(sys.argv) not in (8, 10):
        print(__doc__)
        sys.exit(1)
    (fts_path, xts_path, progress_path, template_path, out_path,
     methodology_template_path, methodology_out_path) = sys.argv[1:8]
    data_use_template_path, data_use_out_path = sys.argv[8:10] if len(sys.argv) == 10 else (None, None)

    fts_data = extract_dashboard_data(fts_path)
    xts_data = extract_dashboard_data(xts_path)
    fts, xts = fts_data['overall'], xts_data['overall']
    # Carfentanil strips are not fentanyl strips (see common.is_carfentanil_strip): leave them out of the landing-page FTS figures.
    fts_data = dict(fts_data, lots=[l for l in fts_data['lots'] if not l.get('not_fentanyl_target')])
    fts_brands = len({l['brand'] for l in fts_data['lots']})
    xts_brands = len({l['brand'] for l in xts_data['lots']})
    fts_top, fts_counts = _top_interferents(fts_data, 1)
    xts_top, _ = _top_interferents(xts_data, 3)
    fts_perfect = sum(1 for l in fts_data['lots']
                      if l['fen_run'] and l['fen_rate'] == 100 and l['wat_run'] and l['wat_true_neg'] == l['wat_run'])
    xts_strong = [_xts_split(xts, k) for k in ('2500_di', '2500_tap')]
    xts_strong_frac = sum(p[0] for p in xts_strong) / sum(p[3] for p in xts_strong)
    progress = extract_overall(progress_path)

    version_note = f"Dashboard v{DASHBOARD_VERSION} &middot; updated {datetime.now().strftime('%B %-d, %Y')}"

    html = open(template_path, encoding='utf-8').read()
    replacements = {
        '__FTS_LOTS__': str(fts.get('n_fentanyl_lots', fts['n_lots'])),
        '__FTS_SUBS__': str(fts['n_submissions']),
        '__FTS_RATE__': f"{fts['pooled_fen_rate']:.1f}",
        '__XTS_LOTS__': str(xts['n_lots']),
        '__XTS_SUBS__': str(xts['n_submissions']),
        # Faint test lines (intensity 1-3) are "inconclusive", not detections, so the hub
        # quotes the share of reads that were clearly detected, plus the inconclusive share.
        '__XTS_DI_RATE__': xts_clear_pct(xts, '2500_di'),
        '__XTS_TAP_RATE__': xts_clear_pct(xts, '2500_tap'),
        '__XTS_FAINT_RATE__': xts_faint_pct(xts),
        # Landing-page story ("What we've found so far"); all figures come from the dashboards' own data.
        '__STORY_FTS_BRANDS__': str(fts_brands),
        '__STORY_XTS_BRANDS__': str(xts_brands),
        '__STORY_REPORTS__': str(fts['n_submissions'] + (0 if XTS_UNDER_CONSTRUCTION else xts['n_submissions'])),
        '__STORY_FTS_IN10__': str(round(fts['pooled_fen_rate'] / 10)),
        '__STORY_FTS_WATER__': f"{fts['pooled_wat_rate']:.1f}",
        '__STORY_XTS_IN10__': str(round(xts_strong_frac * 10)),
        '__STORY_XTS_FAINT__': xts_faint_pct(xts),
        '__STORY_FTS_TOP_INTERFERENT__': INTERFERENT_ALIAS.get(fts_top[0], fts_top[0].lower()) if fts_top else 'other drugs',
        '__STORY_FTS_TOP_LOTS__': str(fts_counts.get(fts_top[0], 0)) if fts_top else '0',
        '__STORY_XTS_TOP_INTERFERENTS__': _join([n.lower() for n in xts_top]) if xts_top else 'other medicines',
        '__STORY_FTS_PERFECT__': str(fts_perfect),
        '__FAINT_PHOTO__': _faint_photo(),
        '__PROGRESS_LOTS__': str(progress['n_lots']),
        '__PROGRESS_COMPLETE__': str(progress['n_complete']),
        '__PROGRESS_BOLO__': str(progress['n_bolo']),
        '__HUB_VERSION_NOTE__': version_note,
    }
    missing = [k for k in replacements if k not in html]
    if missing:
        raise RuntimeError(f'template is missing placeholder(s): {missing}')

    html = resolve_xts_blocks(html, live=not XTS_UNDER_CONSTRUCTION)
    for placeholder, value in replacements.items():
        html = html.replace(placeholder, value)
    if XTS_UNDER_CONSTRUCTION and re.search(r'__XTS_|__STORY_XTS_' + ('' if XTS_DRAFT_PAGE else r'|xts\.html'), html):
        raise RuntimeError('hub still mentions the xylazine dashboard while XTS_UNDER_CONSTRUCTION is set; wrap it in <!--XTS_LIVE-->...<!--XTS_END-->')

    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print(f'wrote {out_path} ({len(html)} bytes)')
    print(f"FTS: {fts['n_lots']} lots, {fts['n_submissions']} submissions, {fts['pooled_fen_rate']:.1f}% pooled")
    print(f"XTS: {xts['n_lots']} lots, {xts['n_submissions']} submissions, clearly detected DI {xts_clear_pct(xts, '2500_di')}% / tap {xts_clear_pct(xts, '2500_tap')}%, inconclusive {xts_faint_pct(xts)}% of all detection reads")
    print(f"Progress tracker: {progress['n_lots']} lots, {progress['n_complete']} complete, {progress['n_bolo']} BOLO")

    methodology_html = open(methodology_template_path, encoding='utf-8').read()
    if '__HUB_VERSION_NOTE__' not in methodology_html:
        raise RuntimeError(f'{methodology_template_path} is missing placeholder __HUB_VERSION_NOTE__')
    methodology_html = methodology_html.replace('__HUB_VERSION_NOTE__', version_note)
    with open(methodology_out_path, 'w', encoding='utf-8') as f:
        f.write(methodology_html)
    print(f'wrote {methodology_out_path} ({len(methodology_html)} bytes)')

    # Static data use & protection statement (linked from every page's footer).
    if data_use_template_path:
        data_use_html = open(data_use_template_path, encoding='utf-8').read()
        if '__HUB_VERSION_NOTE__' not in data_use_html:
            raise RuntimeError(f'{data_use_template_path} is missing placeholder __HUB_VERSION_NOTE__')
        data_use_html = data_use_html.replace('__HUB_VERSION_NOTE__', version_note)
        with open(data_use_out_path, 'w', encoding='utf-8') as f:
            f.write(data_use_html)
        print(f'wrote {data_use_out_path} ({len(data_use_html)} bytes)')


if __name__ == '__main__':
    main()
