"""
CSV files for the Flourish charts on the GGIT gas pipelines dashboard, one file per chart.

Each file has exactly the columns the chart binds, in the order it binds them, so it can replace the chart's data sheet as is. The chart list is the "Flourish figure locations" tab of the dashboard text doc (1r2m0Ei1o12gkai3cVCK6at2nQMQLMqNqicWtSo-QWq8).

The numbers come from GGIT-pipelines-summary-sheets-Nov2026-release.ipynb itself: this script runs that notebook's code cells up to its "save Excel" section and builds every file from the frames it leaves behind, so the dashboard cannot drift from the summary tables.

    python make_flourish_csvs.py              # write flourish-csvs/*.csv
    python make_flourish_csvs.py --upload     # also push them to the Drive folder

The highlights chart (28357272) is a table of four Flourish number charts whose values are typed into each chart's settings, not read from data. Its file lists the four numbers for typing in.

The capex map (28357291) has four data sheets. Only "regions" (one row per country with its capex bin) is built here. "lines" (disputed borders), "points" (empty) and "regions_geometry" are the basemap and are not replaced.

--upload works exactly like the LNG terminals script (../2026-q4-lng-terminals/make_flourish_csvs.py, whose upload code this imports): for each chart it updates the CSV file of the same name in the Drive folder, then writes the same values into the Google Sheet of the same name, which is published to the web as CSV for Flourish. Ask before running it: Drive writes need explicit approval each time.
"""

import argparse
import contextlib
import importlib.util
import io
import json
import os
import sys
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
NOTEBOOK = HERE / "GGIT-pipelines-summary-sheets-Nov2026-release.ipynb"
STOP_AT_HEADING = "## save Excel"
OUT_DIR = HERE / "flourish-csvs"

# "Gas pipelines dashboard (current)" on the GEM shared drive
DRIVE_FOLDER_ID = "1so5nNMCQ5aBD_kdyoCfukJw6-baAPjEq"

# Highlight numbers. The Nov 2025 dashboard used "became operational in 2024" and
# "since 2019"; this release moves the first to the last full year.
OPERATIONAL_YEAR = 2025
SINCE_YEAR = 2019

TOP_OWNERS = 20

# Headquarters countries for the ownership chart come from the GEM entity database export in the
# sibling gem-db-ops repo. Refresh it first with: python ../gem-db-ops/gem_entities.py export
ENTITIES_CSV = HERE.parents[3] / "gem-db-ops" / "entities" / "gem_entities.csv"

# Short owner names for the ownership chart's y-axis labels; the backend's full parent name goes in
# the "Full name" column for the popup. A new name in the top list stops the script until it has an
# entry here.
SHORT_OWNER_NAMES = {
    "Gazprom PJSC": "Gazprom",
    "GAIL Ltd": "GAIL",
    "National Petroleum and Natural Gas Pipeline Network Group Co Ltd": "PipeChina",
    "Nigerian National Petroleum Corp": "NNPC",
    "Saudi Arabian Oil Co": "Saudi Aramco",
    "Transnet SOC Ltd": "Transnet",
    "Office National des Hydrocarbures et des Mines": "ONHYM",
    "Indian Oil Corp Ltd": "Indian Oil",
    "Transgaz SA": "Transgaz",
    "Samruk-Kazyna SWF JSC": "Samruk-Kazyna",
    "Turkmengas State Concern": "Turkmengas",
    "National Iranian Gas Co": "NIGC",
    "Ministry of Petroleum (Iran)": "Iran Ministry of Petroleum",
    "Anhui Province Natural Gas Development Co Ltd": "Anhui Natural Gas",
    "Edison SpA": "Edison",
    "Targa Resources Corp": "Targa Resources",
    "Energy Transfer LP": "Energy Transfer",
    "Abu Dhabi National Oil Company PJSC": "ADNOC",
    "Glenfarne Group LLC": "Glenfarne",
    "Power International Holding WLL": "Power International Holding",
    "GSPL Transmission Ltd": "GSPL Transmission",
    "Kinder Morgan Inc": "Kinder Morgan",
    "Oil and Natural Gas Corp Ltd": "ONGC",
    "Bangladesh Petroleum Corp": "Bangladesh Petroleum",
}

# Parent names that the entity database spells differently, for the headquarters lookup only.
# Same entity ID (E100001014273); the database's display name doubles the "Corp".
HQ_NAME_ALIASES = {
    "Bangladesh Petroleum Corp": "Bangladesh Petroleum Corporation Corp",
}

# The km-by-country chart lists only countries with at least this much in-development km.
MIN_COUNTRY_KM = 1000

# Capex map bins, US$ billion of in-development capex per country, as on the live chart.
CAPEX_BINS = [(0, 1), (1, 5), (5, 10), (10, 50), (50, 150)]
# Countries with no in-development capex get their own category, below the US$0–1 billion bin.
ZERO_CAPEX_LABEL = "US$0 billion"

# The capex map joins its regions sheet to its basemap shapes by name, and the basemap uses its own
# spellings (its "Country name" column). GEM names that differ are renamed to the basemap's; a name
# that covers several basemap shapes becomes one row per shape. Built 2026-11-23 against the
# regions_geometry sheet of chart 28357291. GEM places with no shape of their own in that basemap
# (Taiwan, Réunion, French Guiana, Guadeloupe, Martinique, Mayotte, Svalbard, Åland, the joint and
# disputed areas, and others) keep their GEM name and draw nothing, as before.
BASEMAP_NAMES = {
    "United States": "United States of America",
    "Côte d'Ivoire": "Ivory Coast",
    "Türkiye": "Turkey",
    "North Macedonia": "Republic of Macedonia",
    "DR Congo": "Democratic Republic of the Congo",
    "Bahamas": "The Bahamas",
    "Cabo Verde": "Cape Verde",
    "Timor-Leste": "East Timor",
    "Sao Tome and Principe": "São Tomé and Príncipe",
    "Holy See": "Vatican City",
    "Macao": "Macau",
    "Micronesia": "Federated States of Micronesia",
    "Saint Martin (French part)": "Saint Martin",
    "Sint Maarten (Dutch part)": "Sint Maarten",
    "Saint Barthélemy": "Saint-Barthélemy",
    "Saint Helena, Ascension, and Tristan da Cunha": "Saint Helena",
    "Pitcairn": "Pitcairn Islands",
    "Virgin Islands (British)": "British Virgin Islands",
    "Virgin Islands (U.S.)": "United States Virgin Islands",
    "French Southern Territories": "French Southern and Antarctic Lands",
    "Cocos (Keeling) Islands": "Cocos Islands",
    "Christmas Island": "Christmas Islands",
    "Bonaire, Sint Eustatius, and Saba": ["Bonaire", "Sint Eustatius", "Saba"],
    "United States Minor Outlying Islands": ["Johnston Atoll", "Jarvis Island", "Baker Island",
                                             "Howland Island", "Wake Island", "Midway Island",
                                             "Palmyra Atoll", "Kingman Reef"],
}


def run_notebook():
    """Execute the summary notebook's code cells up to the Excel save; return its namespace."""
    os.environ.pop("GDRIVE_API_CREDENTIALS", None)
    nb = json.loads(NOTEBOOK.read_text())
    ns = {}
    scratch = tempfile.TemporaryDirectory()
    cwd = os.getcwd()
    os.chdir(HERE)
    log = io.StringIO()
    try:
        with contextlib.redirect_stdout(log):
            for cell in nb["cells"]:
                src = "".join(cell["source"])
                if cell["cell_type"] == "markdown" and src.startswith(STOP_AT_HEADING):
                    break
                if cell["cell_type"] != "code":
                    continue
                code = "\n".join(l for l in src.splitlines() if not l.lstrip().startswith("%"))
                exec(compile(code, str(NOTEBOOK), "exec"), ns)
                # The notebook names its workbook by today's date in its own folder. Point it
                # at a throwaway folder so this script never touches the real summary workbook.
                if "OUTPUT_DIR" in ns and "excel_writer" not in ns:
                    ns["OUTPUT_DIR"] = Path(scratch.name)
    finally:
        os.chdir(cwd)
        writer = ns.get("excel_writer")
        if writer is not None:
            with contextlib.suppress(Exception):
                writer.close()
        scratch.cleanup()
    print(f"notebook read snapshot {ns['SPREADSHEET_KEY']}, "
          f"Owner and Parent from {ns.get('OWNERSHIP_SHEET_KEY', ns['SPREADSHEET_KEY'])}")
    return ns


def num(frame):
    """The notebook blanks zeros as ""; turn them back into numbers."""
    return frame.apply(pd.to_numeric, errors="coerce").fillna(0.0)


def blank_zero(frame, cols):
    frame = frame.copy()
    for c in cols:
        frame[c] = frame[c].where(frame[c] != 0, "")
    return frame


def highlights(ns):
    """28357272: four typed-in numbers, km rounded the way the live charts show them."""
    p = ns["pipes_df_touse"]
    km = lambda d: d["LengthMergedKm"].sum()
    operating = km(p[p["Status"] == "operating"])
    started = km(p[(p["Status"] == "operating") & (p["StartYearEarliest"] == OPERATIONAL_YEAR)])
    in_dev = p[p["Status"].isin(["proposed", "construction"])]
    new_dev = km(in_dev[in_dev["ProposalYear"] >= SINCE_YEAR])
    gone_year = p["CancelledYear"].where(p["Status"] == "cancelled", p["ShelvedYear"])
    gone = km(p[p["Status"].isin(["cancelled", "shelved"]) & (gone_year >= SINCE_YEAR)])
    rows = [
        (18863378, operating, -5, "operating gas pipelines globally"),
        (18863361, started, -1, f"became operational in {OPERATIONAL_YEAR}"),
        (18863356, new_dev, -2, f"went into development since {SINCE_YEAR}"),
        (18863358, gone, -3, f"cancelled or shelved since {SINCE_YEAR}"),
    ]
    return pd.DataFrame([(vid, round(v), int(round(v, nd)), "km", t) for vid, v, nd, t in rows],
                        columns=["Number chart", "Value", "Rounded", "Unit", "Text"])


def km_over_time(ns):
    """28357276: operating km by start year, construction by construction year, proposed by
    proposal year, from 1980 on. The notebook's Total row is left off."""
    t = ns["km_by_start_year"].drop(index="Total")
    out = pd.DataFrame({"Start year": t.index.astype(int),
                        "Operating": t.iloc[:, 0].round(2).values,
                        "Construction": t.iloc[:, 1].round(2).values,
                        "Proposed": t.iloc[:, 2].round(2).values})
    return out[out["Start year"] >= 1980]


def km_by_country(ns):
    """28357280: in-development km by country, filterable by region, largest first. Only
    countries with at least MIN_COUNTRY_KM of proposed plus construction km are listed."""
    regions = ns["region_df_orig"]
    regions = regions[(regions["Region"] != "--") & (regions["Region"] != "")]
    k = num(ns["km_by_country"].drop(index="Total")[["proposed", "construction"]])
    out = pd.DataFrame({"Region": regions["Region"].values, "Country": regions["Country"].values})
    out["Proposed"] = out["Country"].map(k["proposed"]).fillna(0).round(2)
    out["Construction"] = out["Country"].map(k["construction"]).fillna(0).round(2)
    stray = set(k.index[(k.sum(axis=1) > 0)]) - set(out["Country"])
    assert not stray, f"countries with km missing from the country dictionary: {stray}"
    out = out.drop_duplicates("Country")
    out = out.assign(_t=out["Proposed"] + out["Construction"])
    out = out[out["_t"] >= MIN_COUNTRY_KM]
    out = out.sort_values(["_t", "Country"], ascending=[False, True]).drop(columns="_t")
    return blank_zero(out, ["Proposed", "Construction"]).reset_index(drop=True)


def ownership(ns):
    """28357286: top parent companies by in-development km, with the countries those km are in
    (largest share first). "Owner" is the short name for the axis labels; "Full name", last so the
    chart's existing column bindings don't shift, is the backend's parent name for the popup.
    "Headquarters" is the parent's headquarters country from the GEM entity database."""
    d = ns["owner_parent_calculations_df"]
    d = d[d["Status"].isin(["proposed", "construction"]) & (d["Parent"] != "unknown")]
    piv = d.pivot_table(index="Parent", columns="Status", values="KmOwnership",
                        aggfunc="sum", fill_value=0.0)
    piv = piv.reindex(columns=["proposed", "construction"], fill_value=0.0)
    piv["_t"] = piv.sum(axis=1)
    piv = piv.sort_values("_t", ascending=False).head(TOP_OWNERS)
    where = (d.groupby(["Parent", "Country"])["KmOwnership"].sum()
             .reset_index().sort_values("KmOwnership", ascending=False))
    locs = where.groupby("Parent")["Country"].agg(lambda s: ", ".join(s))
    missing = [n for n in piv.index if n not in SHORT_OWNER_NAMES]
    assert not missing, f"add these to SHORT_OWNER_NAMES: {missing}"
    out = pd.DataFrame({"Owner": piv.index.map(SHORT_OWNER_NAMES),
                        "Pipeline locations": piv.index.map(locs),
                        "Proposed": piv["proposed"].round(2).values,
                        "Construction": piv["construction"].round(2).values,
                        "Full name": piv.index})
    out["Headquarters"] = out["Full name"].map(headquarters(out["Full name"]))
    return out


def headquarters(names):
    """Headquarters country per parent name, matched on the entity's display name (normalized the
    way gem-db-ops does it). Every name must match exactly one entity that has a headquarters."""
    sys.path.insert(0, str(ENTITIES_CSV.parents[1]))
    from gem_entities import norm
    e = pd.read_csv(ENTITIES_CSV, dtype=str, keep_default_na=False)
    e = e[e["merged_into"] == ""]
    e["_k"] = e["display_name"].map(norm)
    hq = {}
    for n in names:
        hits = e.loc[e["_k"] == norm(HQ_NAME_ALIASES.get(n, n)), "hq_country"]
        assert len(hits) == 1 and hits.iloc[0], f"{n}: {len(hits)} entity matches, hq {list(hits)}"
        hq[n] = hits.iloc[0]
    return hq


def capex_bin(v):
    if v == 0:
        return ZERO_CAPEX_LABEL
    for lo, hi in CAPEX_BINS:
        if v < hi:
            return f"US${lo}–{hi} billion"
    raise ValueError(f"capex {v} is above the top bin; add a bin")


def popup_billion(v):
    """One decimal at US$1 billion and up; below that, two significant figures (0.35, 0.042), so
    a small country's popup doesn't read US$0 billion. Written as text so no scientific notation."""
    if v == 0:
        return "0"
    if v >= 1:
        return f"{v:.1f}"
    return np.format_float_positional(float(f"{v:.2g}"), trim="-")


def capex_map(ns):
    """28357291 regions sheet: every country or area in the dictionary, binned by in-development
    capex. Areas with no ISO code (joint regime areas, Canary Islands) keep a blank code and
    simply draw no shape, as on the live chart."""
    regions = ns["region_df_orig"]
    regions = regions[~regions["Region"].isin(["--", ""])].drop_duplicates("Country")
    c = num(ns["capex_by_country"].drop(index="Total"))[ns["IN_DEV_COL"]]
    stray = set(c.index[c > 0]) - set(regions["Country"])
    assert not stray, f"countries with capex missing from the country dictionary: {stray}"
    v = regions["Country"].map(c).fillna(0.0)
    by_status = num(ns["capex_by_country"].drop(index="Total"))
    out = pd.DataFrame({"Country": regions["Country"].values,
                        "CountryISO3166-1alpha-3": regions["CountryISO3166-1alpha-3"].values,
                        "Category": v.map(capex_bin).values, "_v": v.values})
    # Popup values, US$ billion, after the bound columns so the chart's bindings don't shift. The
    # live popup reads "US${{proposed+construction}} billion", so those two names are kept as is.
    for status in ["proposed", "construction"]:
        out[status] = regions["Country"].map(by_status[status]).fillna(0.0).round(1).values
    out["Capex (US$ billion)"] = out["_v"].map(popup_billion)
    out["Country"] = out["Country"].map(lambda c: BASEMAP_NAMES.get(c, c))
    out = out.explode("Country")
    return out.sort_values(["_v", "Country"], ascending=[False, True]).drop(columns="_v")


def capex_table(ns):
    """28357294: in-development capex, US$ billion, a region row then its subregions, then Total."""
    t = num(ns["capex_by_region"])[["proposed", "construction"]]
    t = t.drop(index=("Total", ""))
    rows = []
    for region, sub in t.groupby(level=0, sort=True):
        s = sub.sum()
        rows.append([region, "", s["proposed"], s["construction"]])
        for (_, subregion), r in sub.iterrows():
            rows.append(["", subregion, r["proposed"], r["construction"]])
    s = t.sum()
    rows.append(["Total", "", s["proposed"], s["construction"]])
    out = pd.DataFrame(rows, columns=["Region", "Subregion", "Proposed", "Construction"])
    out["Proposed + Construction"] = out["Proposed"] + out["Construction"]
    cols = ["Proposed", "Construction", "Proposed + Construction"]
    out[cols] = out[cols].round(1)
    return blank_zero(out, cols)


FILES = {
    "gas-dashboard-28357272-highlights.csv": (28357272, highlights),
    "gas-dashboard-28357276-km-over-time.csv": (28357276, km_over_time),
    "gas-dashboard-28357280-km-by-country.csv": (28357280, km_by_country),
    "gas-dashboard-28357286-ownership.csv": (28357286, ownership),
    "gas-dashboard-28357291-capex-map-regions.csv": (28357291, capex_map),
    "gas-dashboard-28357294-capex-by-subregion.csv": (28357294, capex_table),
}


def lng_uploader():
    """The LNG script's Drive upload code, pointed at the gas folder."""
    path = HERE.parent / "2026-q4-lng-terminals" / "make_flourish_csvs.py"
    spec = importlib.util.spec_from_file_location("lng_flourish", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    mod.DRIVE_FOLDER_ID = DRIVE_FOLDER_ID
    return mod.upload


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--upload", action="store_true",
                    help="also create/update the files in the Drive folder (get approval first)")
    args = ap.parse_args()

    ns = run_notebook()
    OUT_DIR.mkdir(exist_ok=True)
    written = []
    for name, (viz_id, build) in FILES.items():
        frame = build(ns)
        path = OUT_DIR / name
        frame.to_csv(path, index=False)
        written.append(path)
        print(f"{viz_id}  {len(frame):>4} rows  {name}")

    if args.upload:
        # the highlights numbers are typed into Flourish, so that file is for reading only
        print(f"\nuploading to Drive folder {DRIVE_FOLDER_ID} (Flourish links below):")
        lng_uploader()([p for p in written if "highlights" not in p.name])


if __name__ == "__main__":
    sys.exit(main())
