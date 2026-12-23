# GGIT gas pipelines — summary sheets, November 2026 release

Production run for the November 2026 GGIT gas-pipelines release. Builds the gas tabs of the
official GEM summary-tables workbook
([`1NbEpGt2K5nY…`](https://docs.google.com/spreadsheets/d/1NbEpGt2K5nY0XTSB_vlOyw9Ug8ZmvvOaRPuO9TgISIw/edit)).

The method is documented in full in `../2026-q2-oil-pipelines/README.md` — **read that
first.** This folder is a fork of the notebook validated there, with the same eight sheets,
the same fuel buckets, the same cost model, and the same tunable parameters. Only three
things differ, all described below: how the Sheet is read, how the header row is found, and
**the capex tabs are now fuel-filtered**.

## Files

| File | Tracked? | What it is |
|---|---|---|
| `GGIT-pipelines-summary-sheets-Nov2026-release.ipynb` | yes | the notebook; committed output-free until the real run |
| `GGIT-Summary-Sheets-Gas-{YYYY-MM-DD}.xlsx` | no (gitignored) | notebook output, one per run |

## Running it

Set the three knobs in the config cell, then Restart & Run All:

- `FUEL_TYPE` — `"Gas"` for this release. (`"Oil"` / `"NGL"` still work; that's the GOIT run.)
- `SPREADSHEET_KEY` — **must be repointed at the Nov 2026 snapshot before publication.** It
  currently points at the rolling live backend (`1foPLE6K…`) so the notebook can be
  previewed mid-cycle, and prints a loud warning while it does. Past snapshots are listed in
  the config cell for reference.
- `REGION_NAME` — `"Global"`, or a tracker code (`"AsiaGasTracker"`, `"EuroGasTracker"`,
  `"AfricaGasTracker"`, `"LatinAmericaTracker"`). One run per region.

`MIN_REGION_DATAPOINTS` / `MIN_SUBREGION_DATAPOINTS` (both `3`) sit in the cost cell rather
than the config cell — they are a standing methodology rule, not a per-run knob. See
[section 4](#4-a-cost-average-needs-at-least-3-datapoints) before changing either.

## What differs from the June 2026 GOIT notebook

### 1. Reads go through `gem-db-ops` / `gws`, not `pygsheets`

The `gem-analysis` service account was deleted on 2026-07-31, so
`pygsheets.authorize(service_account_env_var="GDRIVE_API_CREDENTIALS")` — the load cell in
every pre-August notebook — cannot work. This notebook reads through the sibling
`gem-db-ops` repo instead, which wraps the read-only `gws-gem` profile:

```python
sys.path.insert(0, str((Path.cwd() / "../../../../gem-db-ops").resolve()))
import gem_sheets
gem_sheets.read_tab_values(title, sheet_key)
```

**Call `read_tab_values(title, sheet_key)` directly. Do not route these reads through the
`gem_sheets.py` CLI:** `--sheet-key` is silently ignored for its four registered tabs
(`Gas pipelines`, `Oil/NGL pipelines`, `Pipeline operators/owners`, `Hydrogen pipelines`),
because `resolve_tab` returns a `SheetTab` that already carries `PIPELINES_SHEET_KEY` and
`pull_tab` uses that in preference to the flag. Asking the CLI for a snapshot silently
hands back the rolling backend. This produced a ~1.2% error before it was spotted; the
notebook avoids the CLI entirely.

Only three tabs are read: `Gas pipelines`, `Country ratios by pipeline`, and
`Country dictionary`. The June notebook's input list also names `Pipeline operators/owners`
and `Parent metadata (3/3)`; neither is needed, because the km-by-owner sheet is built from
the `Parent` column on the ratios tab.

### 2. The header row is detected, not pinned

The June notebook used pygsheets' `start="A2"`/`"A3"` offsets, and its own comments record
that those drifted twice in a month (the ratios tab gained an A1 run-stamp row on
2026-08-05; the Country dictionary lost its banner on 2026-08-02). `read_tab` instead scans
the first eight rows for one containing a required set of column names, and raises a
`KeyError` naming the missing columns if it can't find one. A banner row appearing or
disappearing upstream no longer shifts every column silently. Against the live backend on
2026-09-02 it resolved to rows 2 / 1 / 0 respectively.

Column renames across releases are handled the same way, via `COLUMN_ALIASES`: the backend
renamed `Countries` → `CountriesOrAreas` between the Dec 2024 and Nov 2025 snapshots, and
either name resolves to the canonical one.

### 3. The capex tabs are fuel-filtered — **not comparable with published tables**

This is the one deliberate methodology change, and it matters for anyone comparing releases.

Published GGIT gas capex tables through the **November 2025** release summed **every fuel**
into the "gas pipelines" capex tabs — oil, NGL, LPG, CO2 and naphtha rows included. The
cause was in the Nov 2025 notebook (`../2025-q4-gas-pipelines/…-costs.ipynb`, cells 70 and
72): the `CostUSDEstimate` assignment and the capex pivot both ran on the unfiltered
`country_ratios_df`, while the kilometre tabs in the same notebook correctly used the
gas-only `country_ratios_fuel_df`. So the km tables were gas; the capex tables were all
pipelines.

The June 2026 GOIT notebook already fixed this by pivoting on `country_ratios_df_subset`,
and this fork inherits the fix. Size of the effect, recomputed from the release snapshots:

| Release | figure | as published (all fuels) | gas only |
|---|---|---|---|
| Nov 2025 | US in-development capex, US$ bn | 82.82 | 65.05 |
| Nov 2025 | global in-development capex, US$ bn | 714.6 | 554.1 |
| Dec 2024 | US in-development capex, US$ bn | 48.80 | 35.54 |
| Dec 2024 | global in-development capex, US$ bn | 762.0 | 513.4 |

The last code cell before the save (`SHOW_UNFILTERED_CAPEX = True`) prints both bases plus a
by-fuel breakdown of what the old method was picking up, so the delta goes into the release
notes rather than being rediscovered. Set it to `False` to skip.

**Flag this in the release notes.** A year-on-year comparison against any published gas
capex figure before the 2026 tables is apples-to-oranges.

### 4. A cost average needs at least 3 datapoints

**Standing rule, set 2026-09-02:** no published cost-per-km average may rest on fewer than
3 unique pipelines. `MIN_REGION_DATAPOINTS = MIN_SUBREGION_DATAPOINTS = 3`; a level below
the threshold inherits the tier above it (subregion → region → global) instead of
publishing its own mean. The two constants are one rule split by tier — keep them in step.

The case that prompted it: Nov 2025 applied no threshold at all, only a fallback for
subregions with *zero* datapoints, and so published **Melanesia at US$0.48M/km off a single
pipeline** against Oceania's US$2.68M/km — a fivefold understatement carried into that
release's capex. The June 2026 GOIT notebook did have thresholds, but at 5/5, and its
README documented the subregion one as 3; that mismatch is now resolved in favour of 3.

Scale of the effect: on both the Nov 2025 snapshot and the current backend, **no subregion
sits in the 3–4 datapoint band** — the smallest non-zero samples are Melanesia (1) and then
South-eastern Asia (8) — so the threshold binds only on Melanesia, Micronesia and Polynesia,
and the choice between 3 and 5 is numerically a no-op today. It is a policy guard against
the next thin subregion, not a change to current figures.

**Applied retroactively to Nov 2025 on 2026-09-04.** Global in-development capex moved
554.1 → 554.8, all of it Papua New Guinea (0.15 → 0.86), and Melanesia's cost per km
0.48 → 2.68. Rewritten in the published summary tables (`Pipeline capex estimates by
region` / `… by country/area`, plus a Changelog row), the wiki cost-estimates page, and
`../2025-q4-gas-pipelines/dashboard-refresh/`. Every Nov 2025 figure quoted elsewhere in
this README is the **pre-restatement** no-threshold basis — read 554.1 as 554.8, 396.2 as
396.9, 350.8 as 351.9 and 3,774.0 as 3,775.5 when comparing against the published tables.

June 2026 oil/NGL was restated the same day, and there the rule moves real money in the
other direction — six sparse levels stop inheriting and publish their own, cheaper means,
taking oil operating capex 1,053.7 → 1,047.4 and NGL operating 182.9 → 162.3 US$ bn. See
`../2026-q2-oil-pipelines/README.md`.

The `DataPoints` column is preserved in both `Cost per km by …` tabs, and the notebook
prints each suppressed subregion with its sample size, so the rule is auditable per run.

## Run of 2026-09-02 — live backend, corrected basis

Executed end to end against the **live rolling backend** (`1foPLE6K…`), not a release
snapshot, to get current capex on the fixed fuel-filtered basis. Provisional, not
publishable — see the guard note below. 4,353 gas rows → 4,314 after the row and fuel
filters; 7,112 ratio rows; 299 countries; 152 countries with non-zero capex; 1.517 M km
tracked; 896 projects / 211.5 K km in development. Output:
`GGIT-Summary-Sheets-Gas-2026-09-02.xlsx` (gitignored).

Global capex, US$ bn, gas only, compared with the Nov 2025 release **recomputed on the same
gas-only basis** (not the published all-fuel numbers):

| status | Nov 2025 (gas only) | live 2026-09-02 | delta |
|---|---|---|---|
| proposed | 396.2 | 425.1 | +28.9 |
| construction | 157.9 | 164.2 | +6.3 |
| **in development** | **554.1** | **589.3** | **+35.3** |
| shelved | 108.2 | 110.8 | +2.6 |
| cancelled | 350.8 | 341.4 | −9.4 |
| operating | 3,774.0 | 3,800.0 | +26.0 |
| idle | 9.2 | 9.4 | +0.2 |
| mothballed | 40.1 | 40.8 | +0.7 |
| retired | 13.1 | 14.9 | +1.8 |

Largest country movements in in-development capex, US$ bn: United States 65.05 → 82.76
(+17.7), Kazakhstan 11.53 → 22.51 (+11.0), China 84.73 → 92.73 (+8.0), Russia 61.95 → 67.19
(+5.2); India 29.85 → 23.99 (−5.9) and Iran 27.40 → 23.27 (−4.1) fell.

Two caveats on reading those deltas:

- **They mix project changes with cost-model recalibration.** The trimmed cost window moved
  (2.5%/97.5% quantiles 140,433 / 19,991,836 at Nov 2025 vs 134,910 / 18,641,825 today), so
  every subregional mean per-km cost shifted slightly and every estimated row moved with it.
  A country whose pipelines didn't change can still show a small delta.
- **The US now reads 82.76 on the gas-only basis, against 82.82 published for Nov 2025 on
  the all-fuel basis.** That near-identity is a coincidence of two offsetting changes and
  will be misread as "no change" by anyone comparing the two published tables. The
  like-for-like move is 65.05 → 82.76, a 27% increase in US gas-pipeline capex.

The pipes-vs-ratios consistency guard **fires** on the rolling backend (proposed +78 km,
construction +202 km, operating +1,168 km against a 25 km tolerance). That is the guard
working, not a notebook bug — the ratios tab is regenerated as part of cutting a release, so
mid-cycle the two tabs legitimately disagree, and the figures above inherit that gap. The
run above was executed with errors allowed so the downstream cells would still produce the
tables. It must pass on the Nov 2026 snapshot before anything is published; if it doesn't,
the backend ratios refresh hasn't run. The failure output names the offending pipelines,
which on the live data are mostly duplicate/renamed pairs that cancel out.

## Run of 2026-11-17: interim snapshot and draft workbook

The notebook now reads the interim snapshot (`1M6QjSscN7ck2XpiSKQvTcfMbtMP_FHWwjwnOreGMOvU`, taken Nov 17 2026 before ownership landed, after refreshing the route lengths). The guard passes. Global output sits next to the notebook and each regional run is in `regional/<tracker code>/`, one run per `REGION_NAME`.

`draft-workbook/write_draft.py` is the only step beyond the notebook. It reads the Global xlsx and overwrites the six gas tabs and the cost per km tab of the DRAFT summary workbook in the release Drive folder (dry run first with the `dry` argument, real writes through `gws-gem-write`, so each run needs approval). The owner tab is provisional until the parent research lands. `find_cell.py` is the small gws helper it imports. Re-run the notebook and the writer after the final snapshot.

## Run of 2026-11-19: October 2026 release snapshot

The release is called the **October 2026 release** (decided 2026-11-19), so the copyright tab on the live tracker, the download filenames (`--release-month 2026-10`) and the draft banners all say October 2026. Before the snapshot, the normalized routes checkout was 9 commits behind; after updating it, `route_lengths.py --write` refreshed both length tabs (5,486 lengths, up 18, and 7,460 country rows). The live tracker was then copied to `1WffDjdiYVhx_59dofNcE5sb7BdGu3v6iOjTyxd1Z8a4`. Ownership is still provisional in that copy.

The notebook reads that snapshot. The guard passes with every status within 0.1 km. Global and the four regional runs are written next to the notebook and in `regional/<tracker code>/`. In-development capex is US$628.2 bn on the gas-only basis (763.1 bn on the old all-fuel basis), against 636.1 in the Nov 17 interim run. Most of that change is in Iran and Pakistan, where about 2,600 km moved from construction to shelved. The downloads (`GEM-GGIT-Gas-Pipelines-2026-10.*`, 4,608 rows) pass `data-release-qc.py` with 0 FAIL and the four known WARNs, and their km by status match the notebook exactly. `write_draft.py` wrote the draft workbook. The only formatting fix needed was the top border on the owner tab's Total row, which moved up one row.

## Run of 2026-11-23: final snapshot and publish

Ownership landed on 2026-11-23: the owner and parent fixes went into the live tracker and the "Owner/parent formatted" tab was rebuilt with `owner_parent_strings.py` (retired 2026-11-24, now in `releases/owner-parent/_archive/`). A route-lengths dry run on the live tracker found nothing to change (5,486 lengths and 7,460 country rows, as on Nov 19). The live tracker was then copied to the final snapshot `1Uew62GXb2nA4bPD20P87BAUsuaUXFZlOjnXVO-GPB7E`, which matched the live tracker cell for cell on every tab the release reads.

On 2026-11-24 the Gas pipelines tab's Owner, OwnerEntityIDs, Parent and ParentEntityIDs columns (V to Y) were repointed to look up the ownership team's handoff tab, "Ownership tracker handoff - 2026/11/24", by ProjectID. The "Owner/parent formatted" tab and `owner_parent_strings.py` no longer feed the tracker. Owner no longer follows the Pipeline operators/owners tab, so a later owner fix must also be made in the handoff row, with that row's "Baird edited" cell set to yes. The handoff first covered only 4,086 of the 4,628 Gas ProjectIDs, so the other 542 were appended to it the same day (540 with no owner, written as "unknown [unknown %]" for owner and parent and "unknown" for both ID columns, plus P7776 and P8081). A ProjectID added to the Gas tab later needs its own handoff row, or it shows "--" and "unknown".

The notebook reads that snapshot. The guard passes with every status within 0.1 km. Against the Nov 19 run, the only tab that changed, globally and in all four regions, is km by owner, which grew from 600 to 776 owners as parents were resolved. Capex stays US$628.2 bn in development on the gas-only basis. The gas capex tabs ship on that gas-only basis (decided 2026-11-23); each fuel's capex counts only that fuel. The three Iraq rows restored in October (P1851, P1853, P6823) stay as they are.

The downloads were rebuilt from the snapshot into `releases/downloads/data-files/2026-11-23/` (4,608 rows). They pass `data-release-qc.py` with 0 FAIL and the four known WARNs, km by status matches the notebook exactly, and only the Owner, Parent and ParentEntityIDs columns differ from Nov 19. The four files were uploaded to the "data-files-Nov23" Drive folder in the release folder. They are not committed. On 2026-11-24 they were rebuilt again from the v2 snapshot into `releases/downloads/data-files/2026-11-24/`, which is the official build. It passes QC with 0 FAIL and the same four WARNs. Against an earlier Nov 24 build made before the fixes, only Owner (2 rows), Parent (182) and ParentEntityIDs (180) differ. Those files are in the "data-files-Nov24" Drive folder. The Nov 23 files are superseded.

`write_draft.py` rewrote the draft workbook from the final Global xlsx, without the provisional owner note, and the owner tab's Total-row line was moved to the new last row. The final gas tabs were then copied into the published summary workbook (`1NbEpGt2K5nY…`) over the existing tabs, keeping their sheet IDs, plus the new cost per km tab. The banners say "Gas Pipelines data, October 2026 release", the workbook is titled "Summary tables - GGIT (pipelines October 2026 release, terminals October 2026 release)", and a Changelog row records the gas-only capex change. The wiki page [GGIT and GOIT cost estimates](https://www.gem.wiki/GGIT_and_GOIT_cost_estimates) got its "October 2026 data release" gas section on 2026-11-23; its cost per km figures match the final tables.

## Run of 2026-11-24: parents from the ownership handoff

The km by owner tab and the dashboard ownership chart were rebuilt from the Owner and Parent columns of the live Gas pipelines tab, which since 2026-11-24 look up the ownership team's handoff tab. The notebook has `OWNERSHIP_SHEET_KEY` and takes Owner and Parent from that key's pipelines tab by ProjectID, not from the ratios tab. It now equals `SPREADSHEET_KEY`; set it to the live tracker to preview handoff edits made after the snapshot.

The parent parser now reads each parent's own bracket. The old one paired the cell's percentages with parents in order, so an "[unknown %]" before a known share gave the shares to the wrong parents. Parents with an unknown share split whatever the known shares leave, evenly: one parent alone gets 100%. A pipeline whose shares add up to more than 100% is scaled down to 100% and printed for fixing in the handoff tab (Vector, P0277, was "Enbridge Inc [10000.00%]" and was fixed the same day; the other three are below). Against Nov 23 only the km by owner tab changed, globally and in every region: 987 owners instead of 775, and unknown in-development km fell from 78,470 to 50,636. On the dashboard only the ownership CSV changed.

PipeChina was split across several parents because the ownership data names its subsidiaries (PipeChina Southwest Pipeline, West-East Gas Transmission, the provincial PipeChina companies and others) as parents, and the entity database gives none of them a parent. On 2026-11-24 the Parent of 181 handoff rows was set to National Petroleum and Natural Gas Pipeline Network Group Co Ltd at 100% (E100000001595), marked "yes" in the "Baird edited" column; Owner was left alone. Only companies with PipeChina in their name, or West-East Gas Transmission, were rolled up. Provincial networks without the PipeChina name (the Henan companies, Guangxi Guangtou and others) and GSPL Transmission (a GSPC subsidiary) still stand as their own parents. The ownership team has been asked to make PipeChina the parent in their data so the next handoff carries it. After the rollup PipeChina is second on the dashboard chart with 19,700 km in development, and the owner count is 967.

The other three pipelines over 100% were researched and fixed in the handoff tab on 2026-11-24, marked "yes" in "Baird edited". Papua LNG Pipeline (P4209) had the pre-entry partner shares plus the state's 22.5% on top; it now carries the split announced in September 2026: ExxonMobil 34.1%, Santos 21.0%, TotalEnergies 20%, ENEOS 2.4%, Kumul 20.5% and MRDC 2%. That split depends on TotalEnergies' sale and the state's entry, which were not yet complete. BRZ–WHPs–Ras Laffan (P5819) is QatarEnergy 93% and ExxonMobil 7%, per QatarEnergy LNG and ExxonMobil. Samburgskoye (P8361) listed its own owner, Arktikgaz, as a parent; Arcticgas is 50% Novatek (Novatek's 2023 annual report) and 50% Gazprom Neft, so the parent is now those two at 50% each.

The ratios tab was repaired the same day. Its Owner and Parent columns now look up the Gas and Oil/NGL pipelines tabs, CostEuroPerKm reads CostEuro from those tabs, and H2Status and H2Type are a constant "--" because neither pipelines tab has an H2 column any more. Row 3 holds the formulas and was copied down to every row, as `route-lengths/` does. Oil rows still read "unknown" where the Oil/NGL tab's own Parent column does.

The live tracker was then copied to the release snapshot `1K6rY0I_Uo4F6B0nRdApE7IPhWeoihPGzqJpjuSQ68m8` ("Nov 24 2026 snapshot v2, after handoff fixes"), which matched the live tracker on every tab the release reads. An earlier Nov 24 copy, `1fTWx2ftj…`, was taken before these fixes and is stale. The notebook reads the v2 snapshot for everything. Against Nov 23, only the km by owner tab changed, globally and in every region: 966 owners, with PipeChina second at 19,700 km in development. The draft workbook was rewritten with `write_draft.py` (`SNAP` and `GXLSX` set to the new snapshot and xlsx). In the published workbook only the owner tab was replaced: 191 rows were inserted above the last owner so the borders follow, and the values were copied from the draft. The dashboard CSVs were rebuilt and uploaded; only the ownership one changed.

Full precision in the published workbook (2026-12-09): `write_draft.py` had rounded every value to 2 decimals before writing, so the six gas tabs held rounded numbers and a few displayed one unit off (34.49875 km stored as 34.50, shown as 35). The 1,353 rounded cells were rewritten at full precision from `GGIT-Summary-Sheets-Gas-2026-11-24.xlsx`, which matched every published cell within 0.005 (the `-v2` file does not match the published owner tab). Record in the gitignored `full-precision-rewrite-2026-12-09.csv`. The writer no longer rounds; the number formats do.

## Run of 2026-11-24 (evening): final snapshot v3

Once the data set was locked, the live tracker was copied to the final snapshot `1pn8Opa_1zHA_9FZDSyOlV62ZbFjfXTwTMno26Iu8qls` ("Nov 24 2026 snapshot v3, final"). It matched the live tracker cell for cell on the Gas pipelines, ratios, Country dictionary, data dictionary, copyright and Acronyms tabs. Against v2 only three owner fixes changed: India–Myanmar–Bangladesh (P0928) now lists GAIL, ONGC and Bangladesh Petroleum Corp all at unknown share, Enable Gas Transmission (P8150) has a new Owner, and three Lukoil-KaliningradMorneft rows gained "LLC" on the ratios tab. The notebook reads v3. With three unknown shares, P0928's 6,900 km proposed now splits 2,300 km to each parent instead of all to GAIL. That is the only change in the summary tables (km by owner, Global and Asia), so in the published workbook only those three owner rows were rewritten. On the dashboard only the ownership chart changed: ONGC and Bangladesh Petroleum enter the top 20, Energy Transfer and ADNOC drop out. The entity database spells Bangladesh Petroleum Corp as "Bangladesh Petroleum Corporation Corp", so `make_flourish_csvs.py` has an alias for the headquarters lookup. The downloads were rebuilt from v3 (0 FAIL, same four WARNs) and replace the files in the "data-files-Nov24" Drive folder.

