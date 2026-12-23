# GGIT gas pipelines release checklist — November 2026

Copied from [../../RELEASE-CHECKLIST.md](../../RELEASE-CHECKLIST.md) on 2026-10-23. Check items off as they are done so the state of the release is visible to anyone who opens this folder.

```
Release:          2026-q4-gas-pipelines
Release month:    2026-10                  (the "October 2026 release", decided 2026-11-19; download filenames, copyright tab, draft banners)
Tracker sheet:    1foPLE6K-uqFlaYgLPAUxzeXfDO5wOOqE7tibNHeqTek  ("Pipelines (Gas/Oil/NGL) - main", tab "Gas pipelines")
Release snapshot: 1pn8Opa_1zHA_9FZDSyOlV62ZbFjfXTwTMno26Iu8qls  ("Copy of Pipelines (Gas/Oil/NGL) - main - Nov 24 2026 snapshot v3, final (Oct 2026 release, official)", made 2026-11-24, data set locked). Earlier copies: 1K6rY0I_… (Nov 24 v2, after the handoff fixes), 1fTWx2ftj… (Nov 24, before the PipeChina rollup and share fixes, stale), 1Uew62GX… (Nov 23, final before the owner/parent string rewrite), 1WffDjdi… (Nov 19, ownership provisional), 1f-7LGFW… (ownership hand-off, 2026-10-29), 1M6QjSsc… (interim, 2026-11-17)
Data freeze:      TBD (Asana "Prep for GGIT pipelines update - Q3 2026": start 2026-10-09, due 2026-11-10)
Update cycle:     ../../../updates/2026-q3-gas-pipelines/
Run by:           Baird
```

---

## 1. One-time machine setup

- [x] Python environment with `pandas`, `geopandas`, `shapely`, `openpyxl`
- [x] `gem-tracker-constants` installed editable from this repo
- [x] Local checkout of `goit-ggit-pipeline-routes` (up to date with origin on 2026-10-23)
- [x] Sheet reads through `gws-gem` work: `updates/qc/tracker_qc.py --tracker ggit` read the live tab on 2026-10-23
- [x] Confirm `route-lengths/route_lengths.py --dry-run` reads the sheet (2026-10-27, through `gws-gem`)
- [x] Downloads export reads through `gws-gem` (2026-10-26). A full Gas export ran that way, and the oil and gas map files matched the service-account run feature for feature. Unset `GDRIVE_API_CREDENTIALS` locally, or it takes the service-account path

## 2. Pre-flight

- [ ] Wind-down of the update cycle is done (`updates/2026-q3-gas-pipelines/CHECKLIST.md` section 4): research summaries, carry-over moved to the future-tasks Asana project
- [ ] Data-freeze point agreed with everyone still editing; record it in the header
- [ ] `git pull` in `goit-ggit-pipeline-routes` on freeze day
- [x] Release folder exists: `releases/summary-sheets/2026-q4-gas-pipelines/`
- [x] Checklist copied in, header filled

## 3. Backend QC sweep — tracker sheet and pipeline routes

`python updates/qc/tracker_qc.py --tracker ggit --cycle-start 2026-07-06`

- [ ] Sweep comes back with no FAIL. First run, 2026-10-23: 24 FAIL / 103 WARN checks. **Run of 2026-10-26: 6 FAIL / 95 WARN**. Later that day 2 FAIL / 92 WARN, after the year-range check was dropped (far-future years are not errors) and the P2196 and P5796 diameter units were fixed. Before that, after the status, fuel, length, Egypt/Jordan region, unit, month, URL and WKT fixes (sheet batch 1, 85 cells), fuel matching that ignores case (gem-tracker-constants 0.7.0) and the SYSTEM/NETWORK INFO rule (0.8.0). Still open, all research calls:
  - [x] P2196 and P5796: `Diameter` with no unit (`40`, `38-45`), fixed 2026-10-26
  - [x] P1000 and P7999: mapped route but `RouteAccuracy = "no route"`. Cleared by 2026-10-28
  - [x] P2041 and P7830: `Fuel = oil` on the gas tab. Accepted as-is 2026-10-28: the export leaves them out. P2041 is also on the oil tab, so route-lengths keeps the gas-tab copy
- [x] Run of 2026-10-28, after the worklist triage: 1 FAIL (the accepted P2041/P7830 one) / 37 WARN. Every remaining WARN row is marked `ignore` or `done` on the worklist except about 50 new ones. Fixed the same day (sheet batch, 27 cells): 11 expansion-only rows with no length got `LengthKnown = 0 km` (P2438, P2516, P3187, P3197, P3625, P4059, P5401, P6842, P6843, P7805, P7812); P4861/P4862 Sebei–Xining–Lanzhou got segment names `Original line` and `Parallel line` (the 2010 parallel line, not a duplicate); P5953 `DiameterUnits` trimmed; P8214 `Mdth/d` → `MDth/d`; P4483 got a `ResearcherNotes` line recording both capacity figures. Accepted: 11 new multi-valued diameters, and P0764 Trans-Caspian on the Europe tracker (Caspian rule). Left alone by decision: 15 `Delayed = yes` with no ref
- [x] SYSTEM/NETWORK INFO rows (15 on the gas tab) are dropped from the downloads, map and summary sheets (ruling 2026-10-26). The backend QC lists them as a NOTE. Dropping them removes about 77,000 km, mostly US mainlines that have no segment rows (Columbia, Gulf South, Transco, Florida Gas, Northwest), plus their routes from the map. SYSTEM/NETWORK ROUTE rows are kept. **Reversed in part on 2026-12-04:** six of these rows hold a route that no other row draws (Columbia, Florida Gas, Transco, Bulgaria, Luxembourg, FortisBC), so their SegmentName was changed to `Full system/network info` and they are kept from the next release on, adding about 50,700 km. The other seven stay `SYSTEM/NETWORK INFO`: China–Russia East and Guizhou would double-count their segments, and five have no route
- [ ] Work through the WARNs, or note why they are acceptable for this release
- [ ] Reconcile routes against `goit-ggit-pipeline-routes` (the step 4 run reports both directions). Run of 2026-10-28 (routes at `93558924`): every exported ProjectID has a route file. 38 route IDs in the gas folder are not exported. 22 are expected: SYSTEM/NETWORK INFO rows, `Status = N/A` rows, and P2041/P7830. The other 16 match no row on either tab and are orphan files: P0482, P0483, P1789, P1851, P1853, P1868, P1869, P1872, P3985, P4602, P5314, P5315, P5638, P6823, P7545, P7617. They do not affect the release. The 13 that are on the Removed tabs were deleted 2026-10-28 (routes `bae0aa56`). P1851, P1853 and P6823 are Iraq gas pipelines that were operating, and they disappeared from the live tab without reaching a Removed tab. They were restored on 2026-10-28 from the `Copy of Gas pipelines` tab, as rows 4627–4629 just above P8376, with formulas filled and a `ResearcherNotes` line. Parent resolves from the Owner/parent tab. P1853 has no length until the next route-lengths `--write`. If the Iraq update dropped them on purpose, for example because they were merged into another row, move them to the Removed tab instead. Route-lengths dry run: fractions all sum to 1, nothing unattributed, 49 pipelines overlap only on named joint areas
- [ ] Fix everything found in the source (sheet or routes repo)

## 4. Length estimation

`route-lengths/` — see `route-lengths/README.md`.

- [x] Boundary layer present
- [ ] Run against the live tracker sheet after the freeze; PROBLEMS list is clean. A pre-freeze run on 2026-10-27 (routes at `b5b3601e`) was clean and was written to both tabs; the only change from 2026-10-23 was dropping P4449's 0 km placeholder row. The 119 `LengthMergedKm = 0` and 50 blank rows did not clear and will not: they have no route file and no known length, so they need research, not this step. On 2026-10-28 the length and route rule was applied by hand to 65 cells. Expansion-only rows with no length got `0`. Three pipe rows had a placeholder `0`, which was blanked. Atlantic Bridge got 6.3 mi on both P7820 and P0154, which look like duplicates. Fifteen expansion-only rows that have a known length became "Not mapped". P8085 and P8086 became "no route". After this, there are 133 zero rows and 34 blank ones. A second pre-freeze run on 2026-10-28 (routes at `3eca2a2f`, after the 13 route deletions and the 3 Iraq rows were restored) was clean and was written to both tabs: 5,467 lengths and 7,461 country rows. P1853 now has 405.5 km. The gas tab has 133 zero rows and 33 blank ones
- [ ] `unattributed_km` ~0; `overlap_km` only on named joint areas
- [ ] `--write` to push both tabs into the tracker sheet (the two output tabs are the approved auto-write carve-out; see `route-lengths/CLAUDE.md`)

## 5. Owner/parent attribution

Notebook: `releases/owner-parent/GOIT-GGIT-owner-parent-importing-ownership-tracker-CURRENT.ipynb`

- [ ] Hand a copy of the tracker data to the ownership team so they can look up parents. The snapshot in the header is that copy (2026-10-29). Every tab matched the live sheet cell for cell, except 9 `#REF!` WKT cells on `Removed oil/NGL/gas pipelines`, an IMPORTRANGE the copy has not been granted access to. Those rows are not exported. Before that, re-run the backend QC once the 2026-10-28 corrections are in, and agree that `Owner` and `Parent` stop changing after the handoff
- [ ] Point the notebook at the tracker sheet, run all cells
- [ ] Missing-parents list is empty

## 6. Import results into the tracker sheet, then snapshot it

- [x] Lengths in the sheet (step 4 `--write`). Written 2026-11-19; the 2026-11-23 dry run found no change
- [x] Owner/parent output imported (2026-11-23 with `owner_parent_strings.py`, now retired to `releases/owner-parent/_archive/`; from 2026-11-24 the Gas tab looks up the "Ownership tracker handoff - 2026/11/24" tab instead)
- [ ] Spot-check a few pipelines: known length vs. estimate vs. merged length
- [x] Copy the sheet into the release's Drive folder (per-action approval) and record its key in the header
- [x] The snapshot is readable through `gws-gem`, and matched the live tracker on every tab the release reads

## 7. Release downloads

`releases/downloads/pipeline_exports.py --pipeline-type Gas` (or the notebook wrapper), pointed at the **release snapshot**.

- [x] Configuration set: `PIPELINE_TYPE`, `SIMPLIFY_FUELS`, filters, routes path, `2026-10` stamp. Use `--release-month 2026-10`; without it the file names carry the month the export runs. Pre-ownership build of 2026-10-29: `--pipeline-type Gas --sheet-key <snapshot> --release-month 2026-11`, 4,605 pipelines. Final build 2026-11-23 from the final snapshot with `--release-month 2026-10`, 4,608 pipelines. Official build 2026-11-24 from the v3 snapshot, 4,608 pipelines (v2 build kept in `2026-11-24-v2/`; only the P0928 Owner and Parent and the P8150 Owner differ). Earlier Nov 24 build from v2, 4,608 pipelines; against Nov 23 only Owner, Parent and ParentEntityIDs changed (the new owner/parent strings) plus the names and wiki links of four Columbia rows (P2556, P3188, P3189, P4447)
- [x] Outputs in `releases/downloads/data-files/2026-11-24/` (official; Nov 23 build kept in `2026-11-23/`) as `GEM-GGIT-Gas-Pipelines-2026-10.{xlsx,geojson,gpkg}` + `-shp.zip`

## 8. Release download QC

- [x] `python releases/qc/data-release-qc.py releases/downloads/data-files/2026-11-24/GEM-GGIT-Gas-Pipelines-2026-10` exits clean. The official build of 2026-11-24 passed with 0 FAIL and the same WARNs. The final build of 2026-11-23 passed with 0 FAIL and the same 4 WARN. The pre-ownership build of 2026-10-29 passed with 0 FAIL and 4 WARN: column order, and the deferred CancelledYear, ShelvedYear and StopYear
- [ ] Fixes made at the source (live sheet **and** snapshot), export re-run; remaining WARNs explained
- [x] Trial run on the live sheet, 2026-10-26. Fuel is all `gas` and no SYSTEM/NETWORK INFO rows remain. A second trial run on 2026-10-28 (4,602 rows) cleared every data FAIL below. The only FAIL left was the copyright month, because the trial ran in October and the file says November. Remaining WARNs: missing CancelledYear, ShelvedYear and StopYear (192 rows, left for the next update cycle by decision 2026-10-28), column order (cosmetic), 14 capacity units not defined in the acronyms tab (13 added to `Acronyms` 2026-10-28; the 14th was a case variant, normalized), and one `DiameterUnits` value of `"  mm"` with leading spaces (trimmed)
  - [x] P4483 `Capacity` is `25.8/18.7`
  - [x] P1145, P3969 and P5023 have `CapacityUnits` but no capacity
  - [x] P2196 and P5796 `Diameter` with no unit (fixed 2026-10-26); P6229 has a unit but no diameter
  - [x] 12 rows where `CapacityBOEd` failed to convert: P0185, P4000, P4483, P5502, P5503, P6039, P6709, P8110, P8214, P8225, P8228, P8328
  - [x] Start or end country missing from `CountriesOrAreas` (P0205, P0316, P0328, P1325, P4267 and others)
  - [x] 5 `Wiki` values that do not start with `http`: a leading tab or space, stripped 2026-10-26 (P3620, P3657, P7685, P7686, P7687)
  - [x] P1000 and P7999 mapped but null geometry (same as section 3). Cleared in the 2026-10-28 trial run
  - [x] Copyright month and file-creation date, fixed 2026-10-26. `Copyright - GGIT` now says November 2026, and the exporter joins each row's cells so the `=TODAY()` date in column B reaches the file

## 9. Summary sheets

Notebook: `GGIT-pipelines-summary-sheets-Nov2026-release.ipynb` (already forked; a preview ran on the live backend 2026-09-02, see README).

- [x] Notebook forked from the June 2026 GOIT notebook, reads through `gem-db-ops`
- [x] Repoint `SPREADSHEET_KEY` from the rolling backend to the snapshot
- [x] Pipes-vs-ratios guard passes on the snapshot (it fired on the live backend in September)
- [x] Run `Global`, then each regional tracker (`AsiaGasTracker`, `EuroGasTracker`, `AfricaGasTracker`, `LatinAmericaTracker`)
- [x] Decide: capex tabs on the gas-only basis (default) or the historical all-fuel basis. Gas-only, decided 2026-11-23, and noted in the published Changelog
- [x] Totals plausible against Nov 2025; row counts and km agree with the step 7 downloads
- [x] README updated with the snapshot run
- [ ] Commit notebook + README (data files stay gitignored)

## 10. Publish and wrap up

- [x] Paste results into the published summary-tables workbook (2026-11-23) (`1NbEpGt2K5nY…`; per-edit approval)
- [ ] **Corrected version, 2026-12-04.** Built from the v3 snapshot with `--corrections corrected-2026-12-04/corrections-2026-12-04.csv` (the six `Full system/network info` rows), OwnerEntityIDs added as in v3, and the xlsx made from the official workbook with the six rows inserted and the Copyright date and note updated. 4,614 pipelines; the other 4,608 rows and their geometries match the Nov 24 files exactly; `data-release-qc.py` 0 FAIL. Outputs in `releases/downloads/data-files/2026-12-04-corrected/`, for the "corrected-Dec04" Drive folder. Summary tables, dashboard and wiki cost-estimates page are on hold until the corrected data is confirmed as the official release (Baird 2026-12-04). A preview is in `corrected-2026-12-04/` (`run_summary.py`, Global and EuroGasTracker xlsx): a baseline run reproduces the published Nov 24 tables exactly, and the six rows add 50,656 operating km (1,117,356 → 1,168,011) and 242.7 US$ bn operating capex (3,869.2 → 4,111.9). Nothing published was changed
- [ ] Distribute the download files. They are in the "data-files-Nov24" Drive folder as of 2026-11-24 (the Nov23 folder is superseded). Note: `.gpkg`/`-shp.zip` cannot be committed from `data-files/` until a `.gitignore` negation is added (see repo CLAUDE.md)
- [ ] Hand the summary-sheet workbooks to whoever writes the report/brief
- [ ] Add `2026-q4-gas-pipelines/` (and the other 2026 Q4 folders) to the folder map in the repo `README.md`
- [ ] Note anything that went wrong this round and fix the tooling or the root checklist
