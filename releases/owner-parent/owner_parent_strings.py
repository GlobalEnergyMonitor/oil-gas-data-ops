"""Build the 'Owner/parent formatted' tab of the pipelines Sheet.

Same logic as GOIT-GGIT-owner-parent-importing-ownership-tracker-CURRENT.ipynb
(kept as-is for the record), but reads through the gws CLI
(route-lengths/sheets_client.py) instead of the dead pygsheets auth.

For each ProjectID on the gas/oil and hydrogen owners tabs, every owner's share is
multiplied through its parents' shares from the ownership-tracker tab, shares
for the same name are summed, and the results are written as
"Name [xx.xx%]; ..." strings. Missing percentages become "unknown %".

Read-only: writes a local xlsx/csv plus a diff against the live tab. Pushing
the result to the Sheet is a separate, approved step.

    python releases/owner-parent/owner_parent_strings.py \
        [--tracker-tab "Ownership tracker - Baird's output - 2026-11-23"]
"""

from __future__ import annotations

import argparse
import datetime
import pathlib
import re
import sys

import numpy as np
import pandas as pd

REPO = pathlib.Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO / 'route-lengths'))
import sheets_client as sc  # noqa: E402

KEY = sc.PIPELINES_SHEET_KEY
OWNERS_TABS = ['Pipeline operators/owners', 'Pipeline operators/owners - HYDROGEN ONLY']
TARGET_TAB = 'Owner/parent formatted'
TRACKER_PREFIX = "Ownership tracker - Baird's output - "
# Older researched parents, used only where the newer tab has none for an owner.
FALLBACK_TAB = 'Ownership tracker handoff - 2025/02/28'


def pct(value):
    """'40.40%' -> 0.404. Some tracker cells hold a bare fraction ('0.207'); read those as fractions."""
    raw = str(value).strip()
    s = raw.rstrip('%').strip()
    if s in ('', '--', 'unknown', 'nan'):
        return np.nan
    if raw.endswith('%'):
        return float(s) / 100.0
    if float(s) > 1:
        raise ValueError(f'ambiguous share {raw!r}: no % sign and above 1')
    return float(s)


def numbered(columns, stem):
    """Owner1..OwnerN / Parent1..ParentN present in the header, in order."""
    nums = sorted(int(m.group(1)) for c in columns if (m := re.fullmatch(rf'{stem}(\d+)', c)))
    return [(f'{stem}{n}', f'{stem}{n}%') for n in nums]


def latest_tracker_tab(backend):
    meta = backend.get_metadata(KEY, 'sheets.properties.title')
    tabs = [s['properties']['title'] for s in meta['sheets']]
    tabs = sorted(t for t in tabs if t.startswith(TRACKER_PREFIX))
    if not tabs:
        raise SystemExit(f'no tab starting with {TRACKER_PREFIX!r}')
    return tabs[-1]


def fmt(frac_by_name):
    """{'name': fraction|nan} -> 'name [xx.xx%]; ...' sorted high to low, nan last."""
    s = pd.Series(frac_by_name, dtype=float).sort_values(ascending=False, na_position='last')
    parts = [f'{n} [unknown %]' if np.isnan(v) else f'{n} [{v * 100:,.2f}%]' for n, v in s.items()]
    return '; '.join(parts)


def add(acc, name, val):
    """Sum shares for a repeated name; nan only if every share is nan (pandas sum(min_count=1))."""
    prev = acc.get(name)
    if prev is None or np.isnan(prev):
        acc[name] = val if prev is None or not np.isnan(val) else prev
    elif not np.isnan(val):
        acc[name] = prev + val


def index_tracker(tracker, label):
    tracker = tracker[tracker['Pipeline Tracker Name'].str.strip() != '']
    dupes = tracker['Pipeline Tracker Name'][tracker['Pipeline Tracker Name'].duplicated()]
    if len(dupes):
        print(f'warning: {label}: {len(dupes)} duplicate names, keeping first: {sorted(set(dupes))}')
    tracker = tracker.drop_duplicates('Pipeline Tracker Name').set_index('Pipeline Tracker Name')
    # Also look owners up by their database name, so an owner renamed to it in the backend still matches.
    if 'name + LET' in tracker.columns:
        alias = tracker[tracker['name + LET'].str.strip() != ''].copy()
        alias.index = alias['name + LET'].str.strip()
        alias = alias[~alias.index.isin(tracker.index) & ~alias.index.duplicated()]
        tracker = pd.concat([tracker, alias])
    return tracker


def parents_of(t, parent_cols):
    return [(t[n].strip(), pct(t[p])) for n, p in parent_cols if n in t.index and t[n].strip()]


def build(owners, tracker, fallback=None):
    """Parents per owner: the tracker tab, else the fallback tab, else the owner itself
    (the notebook's rule: presume owners are parents until researched)."""
    owner_cols = numbered(owners.columns, 'Owner')
    parent_cols = numbered(tracker.columns, 'Parent')
    tracker = index_tracker(tracker, 'tracker')
    if fallback is not None:
        fb_cols = numbered(fallback.columns, 'Parent')
        fallback = index_tracker(fallback, 'fallback')
    log = {'not in tracker': set(), 'parents from fallback': set(), 'owner used as parent': set()}

    owners = owners[owners['ProjectID'].str.strip() != '']
    dup_pids = owners['ProjectID'][owners['ProjectID'].duplicated()]
    if len(dup_pids):
        print(f'warning: duplicate ProjectIDs, last row wins: {sorted(set(dup_pids))}')

    out = {}
    for _, row in owners.iterrows():
        pid = row['ProjectID'].strip()
        own = [(row[n].strip(), pct(row[p])) for n, p in owner_cols if row[n].strip()]
        if not own:
            out[pid] = ('unknown [unknown %]', 'unknown [unknown %]', 'unknown')
            continue

        owner_frac, parent_frac, ids = {}, {}, []
        for name, ofrac in own:
            add(owner_frac, name, ofrac)
            t = tracker.loc[name] if name in tracker.index else None
            f = fallback.loc[name] if fallback is not None and name in fallback.index else None
            if t is None:
                log['not in tracker'].add(name)
            eid = (t['id'].strip() if t is not None else '') or (str(f['id']).strip() if f is not None else '')
            ids.append(eid or 'unknown')
            parents = parents_of(t, parent_cols) if t is not None else []
            if not parents and f is not None:
                parents = [(n, v) for n, v in parents_of(f, fb_cols) if n != 'unknown']
                if parents:
                    log['parents from fallback'].add(name)
            if not parents:
                parents = [(name, 1.0)]
                log['owner used as parent'].add(name)
            for pname, pfrac in parents:
                add(parent_frac, pname, ofrac * pfrac)
        out[pid] = (fmt(owner_frac), fmt(parent_frac), '; '.join(ids))

    df = pd.DataFrame.from_dict(out, orient='index', columns=['OwnerString', 'ParentString', 'OwnerEntityIDString'])
    return df, log


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--tracker-tab', help='defaults to the newest "%s<date>" tab' % TRACKER_PREFIX)
    ap.add_argument('--outdir', default=str(pathlib.Path(__file__).parent))
    args = ap.parse_args()

    backend = sc.get_backend()
    tracker_tab = args.tracker_tab or latest_tracker_tab(backend)
    print(f'ownership tracker tab: {tracker_tab}')

    owners = pd.concat([sc.read_dataframe(KEY, t, header_row=2, backend=backend) for t in OWNERS_TABS], ignore_index=True).fillna('')
    tracker = sc.read_dataframe(KEY, tracker_tab, header_row=1, backend=backend)
    fallback = sc.read_dataframe(KEY, FALLBACK_TAB, header_row=1, backend=backend)
    df, log = build(owners, tracker, fallback)

    for what, names in log.items():
        print(f'{what}: {len(names)} owners')

    stamp = datetime.date.today().isoformat()
    outdir = pathlib.Path(args.outdir)
    xlsx = outdir / f'GEM-pipelines-owner-parent-strings-{stamp}.xlsx'
    df.to_excel(xlsx)
    print(f'\nwrote {xlsx} ({len(df)} rows)')

    # diff against the live tab
    live = sc.read_dataframe(KEY, TARGET_TAB, header_row=1, backend=backend)
    live = live.rename(columns={live.columns[0]: 'ProjectID'}).set_index('ProjectID')
    common = df.index.intersection(live.index)
    changed = {c: int((df.loc[common, c] != live.loc[common, c]).sum()) for c in df.columns if c in live.columns}
    print(f'live tab rows: {len(live)}; new rows: {len(df)}')
    print(f'added ProjectIDs: {len(df.index.difference(live.index))}; dropped: {len(live.index.difference(df.index))}')
    print(f'changed cells among {len(common)} shared ProjectIDs: {changed}')
    diff = pd.concat({'old': live.loc[common], 'new': df.loc[common, live.columns.intersection(df.columns)]}, axis=1)
    mask = np.zeros(len(common), dtype=bool)
    for c in changed:
        mask |= (df.loc[common, c] != live.loc[common, c]).to_numpy()
    diff_path = outdir / f'owner-parent-diff-{stamp}.csv'
    diff[mask].to_csv(diff_path)
    print(f'wrote {diff_path}')


if __name__ == '__main__':
    main()
