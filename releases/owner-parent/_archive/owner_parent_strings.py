"""Build the 'Owner/parent formatted' tab of the pipelines Sheet.

RETIRED 2026-11-24. The Gas pipelines tab now looks up Owner, Parent and their
entity IDs from the ownership team's handoff tab ("Ownership tracker handoff -
<date>"), so this script no longer feeds the tracker. Kept here in case it is
needed again; it has not been run since it moved.

Successor to GOIT-GGIT-owner-parent-importing-ownership-tracker-CURRENT.ipynb
(kept as-is for the record). Reads the Sheet through the gws CLI
(route-lengths/sheets_client.py) and the GEM entity database through the
sibling gem-db-ops repo (gem_entities.py, needs GEM_READONLY_DB_URL).

Each owner name on the gas/oil and hydrogen owners tabs is matched to a
database entity (display name, bare name, local name, abbreviation and every
nameOther alias; Co/Company, Corp/Corporation, S.p.A./SpA and legal-form
differences ignored; duplicates resolved to the entity with parents recorded,
merged entities to their survivor). A matched owner takes its entity ID and its
parents from the database's baked gemParentsJSON chain, the same field the GEM
website's Parent column reads (the gemParentsIds text field is blank for many
entities). The exported ownership-tracker tabs are used only for owners the
database does not have, or has no parent chain for:
the newest "Ownership tracker - Baird's output - <date>" tab, then the
2025/02/28 handoff tab, then the owner as its own parent.

Every owner's share is multiplied through its parents' shares, shares for the
same name are summed, and the results are written as "Name [xx.xx%]; ..."
strings. Missing percentages become "unknown %".

Writes a local xlsx (with a ParentEntityIDString column the tab does not
carry), the owner -> entity match list, the owners needing review, and a diff
against the live tab. --write then pushes OwnerString, ParentString and
OwnerEntityIDString into the tab through gws-gem-write; that is a Sheet write
and needs explicit approval each time.

    python releases/owner-parent/_archive/owner_parent_strings.py \
        [--tracker-tab "Ownership tracker - Baird's output - 2026-11-23"] \
        [--write]
"""

from __future__ import annotations

import argparse
import datetime
import json
import pathlib
import re
import sys

import numpy as np
import pandas as pd

REPO = pathlib.Path(__file__).resolve().parents[3]
sys.path.insert(0, str(REPO / 'route-lengths'))
import sheets_client as sc  # noqa: E402

DB_OPS = REPO.parent / 'gem-db-ops'

KEY = sc.PIPELINES_SHEET_KEY
OWNERS_TABS = ['Pipeline operators/owners', 'Pipeline operators/owners - HYDROGEN ONLY']
TARGET_TAB = 'Owner/parent formatted'
TAB_COLUMNS = ['OwnerString', 'ParentString', 'OwnerEntityIDString']
TRACKER_PREFIX = "Ownership tracker - Baird's output - "
# Older researched parents, used only where the newer tab has none for an owner.
FALLBACK_TAB = 'Ownership tracker handoff - 2025/02/28'
WRITE_CHUNK_ROWS = 2000  # keeps each gws --json payload under sheets_client.MAX_ARG_BYTES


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
        print(f'warning: {label}: {len(dupes)} duplicate names, keeping first')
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


# -- database entities -------------------------------------------------------

ABBR = [(r'\bcompany\b', 'co'), (r'\bcorporation\b', 'corp'), (r'\blimited\b', 'ltd'),
        (r'\bincorporated\b', 'inc'), (r'\band\b', ''), (r'\bthe\b', ''), (r'\bpublic co ltd\b', 'pcl')]
LEGAL = (r'\b(llc|lp|llp|inc|ltd|co|corp|plc|sa|ag|nv|bv|gmbh|spa|srl|as|asa|ab|oy|pcl|pjsc|ojsc|jsc'
         r'|pty|sas|se|kk|bhd|sdn|tbk|pt|de cv|cv)\b')


PARENTS_JSON_SQL = 'SELECT id, "gemParentsJSON" AS j FROM company WHERE NOT deleted'


def load_entities():
    """Every live entity plus its baked gemParentsJSON chain, read live from the database."""
    sys.path.insert(0, str(DB_OPS))
    import gem_entities as ge
    from sqlalchemy import text
    engine = ge._engine(ge.DEFAULT_STATEMENT_TIMEOUT_MS)
    ents = pd.DataFrame(ge.fetch_entities(engine))
    ents['name_other'] = ents['name_other'].map(json.dumps)
    ents = ents.astype(str).replace({'None': '', 'nan': ''}).set_index('entity_id')
    with engine.connect() as cx:
        pj = {f'E{r.id}': r.j or '' for r in cx.execute(text(PARENTS_JSON_SQL))}
    ents['gem_parents_json'] = ents.index.map(lambda e: pj.get(e, ''))
    return ents, ge.norm


class EntityMatcher:
    def __init__(self, ents, norm):
        self.ents, self.norm = ents, norm
        self.index = {'exact': {}, 'canon': {}, 'bare': {}}
        for eid, e in ents.iterrows():
            names = [e['display_name'], e['name'], e['name_local'], e['abbreviation']] + self._aliases(e['name_other'])
            for n in filter(None, names):
                for tier, f in self.tiers():
                    if (k := f(n)):
                        self.index[tier].setdefault(k, set()).add(eid)

    @staticmethod
    def _aliases(v):
        if not v or v == '[]':
            return []
        try:
            x = json.loads(v)
            return [str(a) for a in x if a] if isinstance(x, list) else [str(x)]
        except ValueError:
            return [a.strip() for a in v.split(';') if a.strip()]

    def canon(self, s):
        s = self.norm(s)
        s = re.sub(r'\b(?:[a-z] )+[a-z]\b', lambda m: m.group(0).replace(' ', ''), s)  # 's p a' -> 'spa'
        for a, b in ABBR:
            s = re.sub(a, b, s)
        return re.sub(r'\s+', ' ', s).strip()

    def bare(self, s):
        return re.sub(r'\s+', ' ', re.sub(LEGAL, ' ', self.canon(s))).strip()

    def tiers(self):
        return (('exact', self.norm), ('canon', self.canon), ('bare', self.bare))

    def survivor(self, eid):
        seen = set()
        while eid in self.ents.index and self.ents.at[eid, 'merged_into'] and eid not in seen:
            seen.add(eid)
            eid = self.ents.at[eid, 'merged_into']
        return eid

    def _pick(self, cands):
        """Several entities: survivors only; prefer the one with parents, then the one with a country."""
        c = {self.survivor(x) for x in cands}
        for field in ('gem_parents_ids', 'country'):
            if len(c) <= 1:
                break
            keep = {x for x in c if x in self.ents.index and self.ents.at[x, field]}
            if keep:
                c = keep
        return c

    def match(self, name, tracker_id=''):
        """(entity id or '', how, candidates)."""
        res, how = set(), ''
        for tier, f in self.tiers():
            if (hit := self.index[tier].get(f(name))):
                res, how = self._pick(hit), tier
                break
        tid = tracker_id if tracker_id.startswith('E') or not tracker_id else 'E' + tracker_id
        if tid in self.ents.index and (not res or (len(res) > 1 and self.survivor(tid) in res)):
            res, how = {self.survivor(tid)}, 'tracker id'
        return (next(iter(res)) if len(res) == 1 else ''), how, res

    def parents(self, eid):
        """[(display name, id, fraction|nan)] from the baked gemParentsJSON chain (what the GEM
        website's Parent column reads); [] when the database has none. A share of 0 there marks a
        parent whose share is unknown, so it becomes nan. Merged parents resolve to their survivor."""
        raw = self.ents.at[eid, 'gem_parents_json']
        out = []
        for p in (json.loads(raw) if raw else []):
            pid = self.survivor(f"E{p['id']}")
            share = float(p['share']) if p.get('share') not in (None, '') else 0.0
            frac = share / 100.0 if share > 0 else np.nan
            out.append((self.ents.at[pid, 'display_name'] if pid in self.ents.index else pid, pid, frac))
        return out


# -- build -------------------------------------------------------------------

def build(owners, tracker, fallback, matcher):
    owner_cols = numbered(owners.columns, 'Owner')
    tcols, fcols = numbered(tracker.columns, 'Parent'), numbered(fallback.columns, 'Parent')
    tracker = index_tracker(tracker, 'tracker')
    fallback = index_tracker(fallback, 'fallback')

    owners = owners[owners['ProjectID'].str.strip() != '']
    dup_pids = owners['ProjectID'][owners['ProjectID'].duplicated()]
    if len(dup_pids):
        print(f'warning: duplicate ProjectIDs, last row wins: {sorted(set(dup_pids))}')

    names = sorted({row[n].strip() for _, row in owners.iterrows() for n, _ in owner_cols if row[n].strip()})
    matches = []
    for name in names:
        tid = tracker.at[name, 'id'].strip() if name in tracker.index and 'id' in tracker.columns else ''
        eid, how, cands = matcher.match(name, tid)
        e = matcher.ents.loc[eid] if eid else None
        matches.append({
            'owner': name, 'status': 'matched' if eid else ('ambiguous' if cands else 'not found'),
            'how': how, 'entity_id': eid,
            'db_name': e['display_name'] if eid else '', 'db_parents': e['gem_parents'] if eid else '',
            'candidates': '; '.join(f"{x} {matcher.ents.at[x, 'display_name']} ({matcher.ents.at[x, 'country']})"
                                    for x in sorted(cands) if x in matcher.ents.index) if len(cands) > 1 else '',
            'tracker_id': tid})
    matches = pd.DataFrame(matches)
    eid_of = dict(zip(matches['owner'], matches['entity_id']))

    log = {'parents from database': set(), 'in database, parents from tracker tabs': set(),
           'not in database': set()}
    out = {}
    for _, row in owners.iterrows():
        pid = row['ProjectID'].strip()
        own = [(row[n].strip(), pct(row[p])) for n, p in owner_cols if row[n].strip()]
        if not own:
            out[pid] = ('unknown [unknown %]', 'unknown [unknown %]', 'unknown', 'unknown')
            continue
        owner_frac, parent_frac, oids, pids = {}, {}, [], {}
        for name, ofrac in own:
            add(owner_frac, name, ofrac)
            eid = eid_of.get(name, '')
            oids.append(eid or 'unknown')
            parents = matcher.parents(eid) if eid else []
            if parents:
                log['parents from database'].add(name)
            else:
                log['in database, parents from tracker tabs' if eid else 'not in database'].add(name)
                t = tracker.loc[name] if name in tracker.index else None
                f = fallback.loc[name] if name in fallback.index else None
                ps = parents_of(t, tcols) if t is not None else []
                if not ps and f is not None:
                    ps = [(n, v) for n, v in parents_of(f, fcols) if n != 'unknown']
                parents = [(n, eid if n == name else '', v) for n, v in (ps or [(name, 1.0)])]
            for pname, pid_, pfrac in parents:
                add(parent_frac, pname, ofrac * pfrac)
                if pid_:
                    pids[pname] = pid_
        pstr = fmt(parent_frac)
        pidstr = '; '.join(pids.get(p.rsplit(' [', 1)[0], 'unknown') for p in pstr.split('; '))
        out[pid] = (fmt(owner_frac), pstr, '; '.join(oids), pidstr)

    df = pd.DataFrame.from_dict(out, orient='index', columns=TAB_COLUMNS + ['ParentEntityIDString'])
    df.index.name = 'ProjectID'
    return df, matches, log


# -- write -------------------------------------------------------------------

def write_tab(df, live):
    """Overwrite A:D of the tab in the live tab's row order (new ProjectIDs appended), then verify."""
    order = list(live.index) + [p for p in df.index if p not in live.index]
    dropped = live.index.difference(df.index)
    if len(dropped):
        raise SystemExit(f'refusing to write: {len(dropped)} ProjectIDs on the live tab are no longer built: {list(dropped)[:20]}')
    values = [[''] + TAB_COLUMNS] + [[p] + [str(df.at[p, c]) for c in TAB_COLUMNS] for p in order]
    wb = sc.get_backend(require_write=True)
    for start in range(0, len(values), WRITE_CHUNK_ROWS):
        chunk = values[start:start + WRITE_CHUNK_ROWS]
        a1 = f"'{TARGET_TAB}'!A{start + 1}:D{start + len(chunk)}"
        wb.values_update(KEY, a1, chunk)
        print(f'wrote {a1}')
    back = sc.read_dataframe(KEY, TARGET_TAB, header_row=1)
    back = back.rename(columns={back.columns[0]: 'ProjectID'}).set_index('ProjectID')
    bad = sum(int((back.loc[order, c] != df.loc[order, c]).sum()) for c in TAB_COLUMNS)
    print(f'verify: {len(back)} rows read back, {bad} cells differ from what was written')
    if bad:
        raise SystemExit('verification failed')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--tracker-tab', help='defaults to the newest "%s<date>" tab' % TRACKER_PREFIX)
    ap.add_argument('--outdir', default=str(pathlib.Path(__file__).parent))
    ap.add_argument('--write', action='store_true', help='push the three tab columns to the Sheet (approval needed)')
    args = ap.parse_args()

    backend = sc.get_backend()
    tracker_tab = args.tracker_tab or latest_tracker_tab(backend)
    print(f'ownership tracker tab: {tracker_tab}')

    owners = pd.concat([sc.read_dataframe(KEY, t, header_row=2, backend=backend) for t in OWNERS_TABS], ignore_index=True).fillna('')
    tracker = sc.read_dataframe(KEY, tracker_tab, header_row=1, backend=backend).fillna('')
    fallback = sc.read_dataframe(KEY, FALLBACK_TAB, header_row=1, backend=backend).fillna('')
    ents, norm = load_entities()
    print(f'database entities: {len(ents):,}')
    df, matches, log = build(owners, tracker, fallback, EntityMatcher(ents, norm))

    print('\nowner names:', len(matches))
    print(matches.groupby(['status', 'how']).size().to_string())
    for what, names in log.items():
        print(f'{what}: {len(names)} owners')

    stamp = datetime.date.today().isoformat()
    outdir = pathlib.Path(args.outdir)
    xlsx = outdir / f'GEM-pipelines-owner-parent-strings-{stamp}.xlsx'
    df.to_excel(xlsx)
    matches.to_csv(outdir / f'owner-entity-matches-{stamp}.csv', index=False)
    matches[matches['status'] != 'matched'].to_csv(outdir / f'owners-needing-review-{stamp}.csv', index=False)
    print(f'\nwrote {xlsx} ({len(df)} rows), owner-entity-matches-{stamp}.csv, owners-needing-review-{stamp}.csv')

    live = sc.read_dataframe(KEY, TARGET_TAB, header_row=1, backend=backend)
    live = live.rename(columns={live.columns[0]: 'ProjectID'}).set_index('ProjectID')
    common = df.index.intersection(live.index)
    changed = {c: int((df.loc[common, c] != live.loc[common, c]).sum()) for c in TAB_COLUMNS if c in live.columns}
    print(f'live tab rows: {len(live)}; new rows: {len(df)}')
    print(f'added ProjectIDs: {len(df.index.difference(live.index))}; dropped: {len(live.index.difference(df.index))}')
    print(f'changed cells among {len(common)} shared ProjectIDs: {changed}')
    mask = np.zeros(len(common), dtype=bool)
    for c in changed:
        mask |= (df.loc[common, c] != live.loc[common, c]).to_numpy()
    diff = pd.concat({'old': live.loc[common], 'new': df.loc[common, TAB_COLUMNS]}, axis=1)
    diff_path = outdir / f'owner-parent-diff-{stamp}.csv'
    diff[mask].to_csv(diff_path)
    print(f'wrote {diff_path}')

    if args.write:
        write_tab(df, live)


if __name__ == '__main__':
    main()
