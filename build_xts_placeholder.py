#!/usr/bin/env python3
"""Swap the built xylazine dashboard for the "under construction" notice.

Usage:
    python3 build_xts_placeholder.py <xts.html>

Run by the weekly-update workflow after the hub and progress tracker have been
built (they read their numbers from the full xts.html) and before the site is
published. While common.XTS_UNDER_CONSTRUCTION is True the file is overwritten
in place with templates/xts_under_construction.html, so the dashboard data never
reaches the published site. When the flag is False this script does nothing.
"""
import os
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import DASHBOARD_VERSION, XTS_UNDER_CONSTRUCTION, XTS_DRAFT_PAGE


def main():
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(1)
    path = sys.argv[1]
    if not XTS_UNDER_CONSTRUCTION:
        print('XTS_UNDER_CONSTRUCTION is False: leaving the full xylazine dashboard in place')
        return
    if XTS_DRAFT_PAGE:
        print('XTS_DRAFT_PAGE is True: publishing the full xylazine dashboard as a draft (no placeholder)')
        return
    template = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates', 'xts_under_construction.html')
    html = open(template, encoding='utf-8').read()
    note = f"Dashboard v{DASHBOARD_VERSION} &middot; updated {datetime.now().strftime('%B %-d, %Y')}"
    if '__XTS_VERSION_NOTE__' not in html:
        raise RuntimeError('template is missing __XTS_VERSION_NOTE__')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(html.replace('__XTS_VERSION_NOTE__', note))
    print(f'wrote the under-construction notice to {path}')


if __name__ == '__main__':
    main()
