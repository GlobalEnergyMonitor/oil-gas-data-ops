"""GEM LNG terminal data-file exports: library + CLI.

Builds the GGIT LNG Terminals release downloads (xlsx, geojson, gpkg, zipped
shapefile) from the website's `lng-export-*.csv` download. Terminals are
points, so there is no route geometry to join (unlike pipeline_exports.py).

The CSV is the data. The About sheet (copyright, citation, acronyms, data
dictionary) is carried over from the previous release's xlsx, with the dates
refreshed. Release notes are optional text the release lead supplies.

CLI example:

    python terminal_exports.py \\
        --csv ../summary-sheets/2026-q4-lng-terminals/GEM-GGIT-LNG-Terminals-2026-q4.csv \\
        --template data-files/templates/GEM-GGIT-LNG-Terminals-2025-09.xlsx \\
        --release-month 2026-10

Reuses export_files() from pipeline_exports.py for the GIS formats, so the
shapefile packaging stays in one place. The xlsx layout is this module's own
(one About sheet plus one data sheet, as in the September 2025 release).
"""

import argparse
import datetime
import sys
from copy import copy
from pathlib import Path

import geopandas as gpd
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font

from pipeline_exports import export_files

DATA_SHEET = 'LNG Terminals'
ABOUT_SHEET = 'About GGIT LNG'
GIS_FORMATS = ('geojson', 'gpkg', 'shp')

# The September 2025 About sheet spells four variables differently from the
# database export. The export's spelling is the truth, so the dictionary rows
# are renamed to match.
DICTIONARY_RENAMES = {
    'CapacityInMtpa': 'CapacityinMtpa',
    'CapacityInBcm/y': 'CapacityinBcm/y',
    'AssociatedTerminal': 'AssociatedTerminals',
    'TotTerminalCostUSD': 'TotKnownTerminalCostsUSD',
}

# The release carries exactly the columns of the website's lng-export CSV, in
# its order (decided 2026-11-25; this reverses the 2026-10-19 decision to drop
# the six alternative-fuel columns). Nothing is dropped.
DROP_COLUMNS = []

# Dictionary rows the September 2025 About sheet lacks or words differently.
# The website split the planned years out of ConstructionYear and FIDYear on
# 2026-11-24, so ConstructionYear is the actual year only and FIDYear is gone.
DICTIONARY_TEXT = {
    'ConstructionYear': 'Year construction began',
    'ConstructionMonth': 'Month, quarter, or half of year construction began',
    'OriginalPlannedConstructionYear': 'Year construction was originally expected to begin',
    'LatestPlannedConstructionYear': 'Year construction was most recently expected to begin',
    'OriginalPlannedFIDYear': 'Year a Final Investment Decision (FID) was originally expected',
    'LatestPlannedFIDYear': 'Year a Final Investment Decision (FID) was most recently expected',
    'ActualFIDYear': 'Year the Final Investment Decision (FID) was taken',
}

# Deliberate <=10-char shapefile field names, taken from the September 2025
# shapefile so downstream users' joins keep working. Columns not listed here
# would be truncated by GDAL, which export_files() reports.
SHAPEFILE_FIELDS = {
    'ProjectID': 'ProjectID', 'UnitID': 'UnitID', 'Country/Area': 'Country_Ar',
    'Wiki': 'Wiki', 'TerminalName': 'TerminalNa', 'UnitName': 'UnitName',
    'FacilityType': 'FacilityTy', 'Fuel': 'Fuel', 'Status': 'Status',
    'OtherNames': 'OtherNames', 'LocalNames': 'LocalNames', 'Language': 'Language',
    'Owner': 'Owner', 'Owner GEM Entity ID': 'Owner_GEM_', 'Parent': 'Parent',
    'Parent GEM Entity ID': 'Parent_GEM', 'ParentHQCountry': 'ParentHQCo',
    'Operator': 'Operator', 'Capacity': 'Capacity', 'CapacityUnits': 'CapacityUn',
    'CapacityinMtpa': 'Capacityin', 'CapacityinBcm/y': 'Capacity2',
    'TotImportLNGTerminalCapacityinMtpa': 'TotImportL',
    'TotImportLNGTerminalCapacityinBcm/y': 'TotImpor2',
    'TotExportLNGTerminalCapacityinMtpa': 'TotExportL',
    'TotExportLNGTerminalCapacityinBcm/y': 'TotExpor2',
    'ProposalYear': 'ProposalYe', 'ProposalMonth': 'ProposalMo',
    'ConstructionYear': 'Constructi', 'ConstructionMonth': 'Construc2',
    'OriginalPlannedStartYear': 'OriginalPl', 'LatestPlannedStartYear': 'LatestPlan',
    'ActualStartYear': 'ActualStar', 'ActualStartMonth': 'ActualSt2',
    'ActualStartYear2': 'ActualSt3', 'ActualStartYear3': 'ActualSt4',
    'ShelvedYear': 'ShelvedYea', 'CancelledYear': 'CancelledY', 'StopYear': 'StopYear',
    'PlannedStopYear': 'PlannedSto', 'ShelvedCancelledStatusType': 'ShelvedCan',
    'TempFacility': 'TempFacili', 'ImportExportOnly': 'ImportExpo',
    'Location': 'Location', 'Region': 'Region', 'SubRegion': 'SubRegion',
    'Prefecture/District': 'Prefecture', 'State/Province': 'State_Prov',
    'Latitude': 'Latitude', 'Longitude': 'Longitude', 'Accuracy': 'Accuracy',
    'AssociatedTerminals': 'Associated', 'PowerPlantsSupplied': 'PowerPlant',
    'Cost': 'Cost', 'CostUnits': 'CostUnits', 'CostUSD': 'CostUSD',
    'TotKnownTerminalCostsUSD': 'TotKnownTe', 'FIDStatus': 'FIDStatus',
    'FIDYear': 'FIDYear', 'Financing': 'Financing', 'Offshore': 'Offshore',
    'Floating': 'Floating', 'FloatingVesselName': 'FloatingVe',
    'VesselOwner': 'VesselOwne', 'VesselOperator': 'VesselOper',
    'LH2': 'LH2', 'NH3': 'NH3', 'SyntheticLNG': 'SyntheticL',
    'RetrofitProposed': 'RetrofitPr', 'AltFuelPrelimAgreement': 'AltFuelPre',
    'AltFuelCallMarketInterest': 'AltFuelCal',
    'OriginalPlannedConstructionYear': 'OrigPlCons', 'LatestPlannedConstructionYear': 'LatePlCons',
    'OriginalPlannedFIDYear': 'OrigPlFID', 'LatestPlannedFIDYear': 'LatePlFID',
    'ActualFIDYear': 'ActualFID',
    'CCS': 'CCS', 'LastUpdated': 'LastUpdate',
}


def apply_corrections(csv_path, corrections_path, out_csv):
    """Apply value corrections to the website export and write the corrected CSV.

    `corrections_path` is a CSV with UnitID, Column, DatabaseValue,
    CorrectedValue, Reason. Values are compared as the export's text, and a
    correction whose DatabaseValue no longer matches the export stops the run,
    so a correction is never applied on top of a newer database edit. Returns
    the corrections frame (for the xlsx Corrections sheet)."""
    raw = pd.read_csv(csv_path, dtype=str, encoding='utf-8-sig', keep_default_na=False)
    corr = pd.read_csv(corrections_path, dtype=str, keep_default_na=False)
    pos = {u: i for i, u in enumerate(raw['UnitID'])}
    stale = []
    for r in corr.itertuples(index=False):
        if r.UnitID not in pos or r.Column not in raw.columns:
            stale.append((r.UnitID, r.Column, 'unit or column missing'))
            continue
        cur = raw.at[pos[r.UnitID], r.Column]
        if cur != r.DatabaseValue:
            stale.append((r.UnitID, r.Column, f'export has {cur!r}, expected {r.DatabaseValue!r}'))
            continue
        raw.at[pos[r.UnitID], r.Column] = r.CorrectedValue
    if stale:
        raise ValueError('corrections that no longer match the export:\n' +
                         '\n'.join(f'  {u} {c}: {why}' for u, c, why in stale))
    raw.to_csv(out_csv, index=False, encoding='utf-8-sig')
    print(f"✓ applied {len(corr)} correction(s) -> {out_csv}")
    keep = raw.set_index('UnitID')
    for col in ('TerminalName', 'UnitName', 'Country/Area'):
        corr[col] = corr['UnitID'].map(keep[col])
    return corr


def _add_corrections_sheet(xlsx, corr, title, intro):
    """Corrections tab after the About sheet: one row per changed value."""
    wb = load_workbook(xlsx)
    ws = wb.create_sheet(title, 1)
    bold = Font(name='Calibri', size=11, bold=True)
    for line in intro:
        ws.append([line])
    ws.append([])
    ws.append(['UnitID', 'TerminalName', 'UnitName', 'Country/Area', 'Column',
               'Database value', 'Corrected value', 'Reason'])
    for c in ws[ws.max_row]:
        c.font = bold
    ws['A1'].font = bold
    cols = ['UnitID', 'TerminalName', 'UnitName', 'Country/Area', 'Column',
            'DatabaseValue', 'CorrectedValue', 'Reason']
    for rec in corr[cols].to_dict('records'):
        ws.append([rec[c] if rec[c] != '' else None for c in cols])
    ws.column_dimensions['B'].width = 32
    ws.column_dimensions['E'].width = 34
    ws.column_dimensions['H'].width = 100
    wb.save(xlsx)


def load_terminals(csv_path):
    """Read the website export and keep LNG rows only (release decision,
    2026-10-19: the NH3 / LH2 / eLNG / Oil rows that share the tracker are out)."""
    df = pd.read_csv(csv_path, encoding='utf-8-sig', low_memory=False)
    n_all = len(df)
    df = df[df['Fuel'] == 'LNG'].reset_index(drop=True)
    print(f"✓ {csv_path}: {n_all} rows -> {len(df)} LNG rows")
    if not (df['Fuel'] == 'LNG').all():
        raise ValueError('non-LNG rows survived the Fuel filter')
    if DROP_COLUMNS:
        df = df.drop(columns=DROP_COLUMNS)
    print(f"  {df.shape[1]} columns, the same as the export" if not DROP_COLUMNS
          else f"  dropped {len(DROP_COLUMNS)} columns -> {df.shape[1]} columns")

    # Blank type or status drops a row out of every summary pivot, so say so loudly.
    for col in ('FacilityType', 'Status'):
        blank = df[df[col].isna()]
        if len(blank):
            print(f"  ⚠ {len(blank)} LNG row(s) with blank {col} (fix in the tracker):")
            print(blank[['UnitID', 'TerminalName', 'UnitName']].to_string(index=False))
    if not df['UnitID'].is_unique:
        raise ValueError('UnitID is not unique in the export')
    return df


def _tidy_numbers(df):
    """Whole-number float columns (years) -> nullable Int64, so 2010.0 does not
    leak into the GIS files."""
    out = df.copy()
    for col in out.columns:
        s = out[col]
        if s.dtype == 'float64' and col not in ('Latitude', 'Longitude'):
            nn = s.dropna()
            if len(nn) and (nn == nn.round()).all():
                out[col] = s.astype('Int64')
    return out


def _gis_frame(df):
    """Point GeoDataFrame from rows that have coordinates. Rows without them
    stay in the xlsx but are dropped from the GIS files (as in Sept 2025)."""
    has_xy = df['Latitude'].notna() & df['Longitude'].notna()
    dropped = df[~has_xy]
    if len(dropped):
        print(f"  {len(dropped)} row(s) without coordinates stay in the xlsx and are "
              f"left out of the GIS files:")
        print(dropped[['UnitID', 'TerminalName', 'Status']].to_string(index=False))
    pts = _tidy_numbers(df[has_xy])
    for col in pts.columns:   # True/blank columns: GDAL needs one type per field
        if pts[col].dtype == object and pts[col].map(lambda v: isinstance(v, bool)).any():
            pts[col] = pts[col].map(lambda v: None if pd.isna(v) else str(v))
    geom = gpd.points_from_xy(pts['Longitude'], pts['Latitude'])
    return gpd.GeoDataFrame(pts, geometry=geom, crs='EPSG:4326')


def _build_xlsx(df, template, out_path, release_label, creation_date, notes):
    wb = load_workbook(template)
    about = wb[wb.sheetnames[0]]
    about.title = ABOUT_SHEET
    del wb[wb.sheetnames[1]]

    # Refresh the dated header lines.
    for r in range(1, 8):
        cell = about.cell(r, 1)
        if isinstance(cell.value, str):
            cell.value = cell.value.replace('September 2025', release_label)
            if cell.value.startswith('File creation date:'):
                cell.value = f"File creation date: {creation_date:%B} {creation_date.day}, {creation_date.year}"

    # Last year's release notes are about last year's database move: drop them,
    # and write this release's only if supplied.
    head_font, body_font = copy(about['A9'].font), copy(about['A10'].font)
    about.delete_rows(9, 6)
    if notes:
        about.insert_rows(9, len(notes) + 2)
        about['A9'] = f"{release_label} Release Notes"
        about['A9'].font = head_font
        for i, line in enumerate(notes):
            about.cell(10 + i, 1, line).font = body_font

    # Dictionary rows: match the export's spelling.
    for r in range(1, about.max_row + 1):
        v = about.cell(r, 1).value
        if v in DICTIONARY_RENAMES:
            about.cell(r, 1).value = DICTIONARY_RENAMES[v]

    # Drop the dictionary rows of the removed columns.
    for r in range(about.max_row, 0, -1):
        if about.cell(r, 1).value in DROP_COLUMNS:
            about.delete_rows(r)

    # Rebuild the data dictionary in the data's column order: keep each row's
    # wording and style, apply DICTIONARY_TEXT, drop rows for columns the data
    # no longer has.
    hdr = next(r for r in range(1, about.max_row + 1) if about.cell(r, 1).value == 'Variable Name')
    old = {about.cell(r, 1).value: about.cell(r, 2).value for r in range(hdr + 1, about.max_row + 1)
           if about.cell(r, 1).value}
    style = [(copy(about.cell(hdr + 1, c).font), copy(about.cell(hdr + 1, c).alignment),
              copy(about.cell(hdr + 1, c).border), copy(about.cell(hdr + 1, c).fill)) for c in (1, 2)]
    gone = [v for v in old if v not in df.columns]
    if gone:
        print(f"  dictionary rows dropped (not in the data): {gone}")
    about.delete_rows(hdr + 1, about.max_row - hdr)
    for i, col in enumerate(df.columns):
        text = DICTIONARY_TEXT.get(col, old.get(col))
        if text is None:
            continue
        for c, val in ((1, col), (2, text)):
            cell = about.cell(hdr + 1 + i, c, val)
            cell.font, cell.alignment, cell.border, cell.fill = (copy(x) for x in style[c - 1])

    dict_vars = [about.cell(r, 1).value for r in range(1, about.max_row + 1)]
    missing = [c for c in df.columns if c not in dict_vars]
    if missing:
        raise ValueError(f"columns with no data-dictionary row: {missing}")

    ws = wb.create_sheet(DATA_SHEET)
    ws.append(list(df.columns))
    for c in ws[1]:
        c.font = Font(name='Calibri', size=11, bold=True)
    for row in df.itertuples(index=False):
        ws.append([None if pd.isna(v) else v for v in row])
    ws.freeze_panes = 'F2'
    wb.save(out_path)
    return len(missing) == 0


def build_release(csv_path, template, out_dir, release_month, notes=None, today=None,
                  corrections=None, corrected_csv=None, corrections_sheet=True):
    today = today or datetime.date.today()
    year, month = map(int, release_month.split('-'))
    release_label = datetime.date(year, month, 1).strftime('%B %Y')
    corr = None
    if corrections:
        corrected_csv = corrected_csv or f"{out_dir}/GEM-GGIT-LNG-Terminals-{release_month}-input-corrected.csv"
        corr = apply_corrections(csv_path, corrections, corrected_csv)
        csv_path = corrected_csv
    df = load_terminals(csv_path)

    Path(out_dir).mkdir(parents=True, exist_ok=True)
    base = f"{out_dir}/GEM-GGIT-LNG-Terminals-{release_month}"

    xlsx = f"{base}.xlsx"
    _build_xlsx(df, template, xlsx, release_label, today, notes)
    if corr is not None and corrections_sheet:
        corr = corr[corr['UnitID'].isin(df['UnitID'])]
        title = f"Corrections {today:%Y-%m-%d}"
        intro = [f"Corrections to the database export, {today:%B} {today.day}, {today.year}",
                 "Each row below is one value that differs from the GEM database export this "
                 "release was built from. A blank cell means the value is empty."]
        _add_corrections_sheet(xlsx, corr, title, intro)
        print(f"  added a '{title}' sheet with {len(corr)} row(s)")
    print(f"✓ wrote {xlsx}")

    gdf = _gis_frame(df)
    dict_df = pd.DataFrame({'VariableName': list(SHAPEFILE_FIELDS),
                            'ShapefileFieldName': list(SHAPEFILE_FIELDS.values())})
    files = export_files(gdf, base, dict_df, formats=GIS_FORMATS)
    return [xlsx] + files


def main(argv=None):
    p = argparse.ArgumentParser(description='Build the GEM LNG terminals release downloads.')
    p.add_argument('--csv', required=True, help="the website's lng-export CSV")
    p.add_argument('--template', required=True,
                   help="previous release's xlsx (source of the About sheet)")
    p.add_argument('--release-month', required=True, help='YYYY-MM, the filename stamp')
    p.add_argument('--out-dir', default='data-files')
    p.add_argument('--release-notes', default=None,
                   help='text file, one release-notes line per line (optional)')
    p.add_argument('--corrections', default=None,
                   help='CSV of value corrections (UnitID, Column, DatabaseValue, '
                        'CorrectedValue, Reason) applied to the export first (optional)')
    p.add_argument('--corrected-csv', default=None,
                   help='where to write the corrected export (with --corrections)')
    p.add_argument('--no-corrections-sheet', action='store_true',
                   help='apply --corrections but leave the Corrections sheet out of the xlsx')
    args = p.parse_args(argv)
    notes = None
    if args.release_notes:
        notes = [l.rstrip('\n') for l in Path(args.release_notes).read_text(encoding='utf-8').splitlines() if l.strip()]
    else:
        print('  note: no --release-notes given; the xlsx About sheet has no release-notes section')
    build_release(args.csv, args.template, args.out_dir, args.release_month, notes,
                  corrections=args.corrections, corrected_csv=args.corrected_csv,
                  corrections_sheet=not args.no_corrections_sheet)
    return 0


if __name__ == '__main__':
    sys.exit(main())
