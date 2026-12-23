"""Corrected gas release, Dec 4 2026: official Oct 2026 files (Nov 24 v3) plus the six
'Full system/network info' rows, built from the v3 snapshot with the corrections CSV.

usage: assemble_corrected.py <official_dir> <build_dir> <out_dir> <owner_ids_json>
"""
import copy, json, shutil, subprocess, sys, zipfile
from pathlib import Path
import pandas as pd, geopandas as gpd, openpyxl

off, bld, out, ids_json = map(Path, sys.argv[1:5])
B = 'GEM-GGIT-Gas-Pipelines-2026-10'
out.mkdir(parents=True, exist_ok=True)
new_ids = json.loads(ids_json.read_text())            # OwnerEntityIDs for the six new rows, from the snapshot
NEW = list(new_ids)

# OwnerEntityIDs for every row: the official file's values, plus the six
o_x = pd.read_excel(off / f'{B}.xlsx', 'Data', dtype=str).fillna('')
ids = dict(zip(o_x.ProjectID, o_x.OwnerEntityIDs)) | new_ids

# GIS files: the exporter's build, with OwnerEntityIDs inserted after Owner the way the v3 files were made
def add_col(gdf, owner, col):
    gdf.insert(list(gdf.columns).index(owner) + 1, col, gdf['ProjectID'].map(lambda p: ids[p]))
    return gdf
g = add_col(gpd.read_file(bld / f'{B}.geojson'), 'Owner', 'OwnerEntityIDs')
g.to_file(out / f'{B}.geojson', driver='GeoJSON')
add_col(gpd.read_file(bld / f'{B}.gpkg'), 'Owner', 'OwnerEntityIDs').to_file(out / f'{B}.gpkg', driver='GPKG')
shp = add_col(gpd.read_file(f'zip://{bld}/{B}-shp.zip'), 'Owner', 'OwnerIDs')
tmp = out / 'shp'; tmp.mkdir(exist_ok=True)
shp.to_file(tmp / f'{B}.shp', driver='ESRI Shapefile', encoding='utf-8')

# combined zip, same layout as the official one: <B>-gis/{geojson,gpkg,shapefile/}
gis = out / f'{B}-gis'
shutil.rmtree(gis, ignore_errors=True); (gis / 'shapefile').mkdir(parents=True)
shutil.copy(out / f'{B}.geojson', gis); shutil.copy(out / f'{B}.gpkg', gis)
for f in tmp.iterdir(): shutil.copy(f, gis / 'shapefile')
with zipfile.ZipFile(out / f'{B}-shp.zip', 'w', zipfile.ZIP_DEFLATED) as z:
    for f in sorted(tmp.iterdir()): z.write(f, f.name)
shutil.rmtree(tmp)
(out / f'{B}.zip').unlink(missing_ok=True)
subprocess.run(['zip', '-qrX', f'{B}.zip', f'{B}-gis'], cwd=out, check=True)
shutil.rmtree(gis)

# xlsx: the official workbook (its formatting kept), with the six rows inserted where the build puts them
b_x = pd.read_excel(bld / f'{B}.xlsx', 'Data', dtype=object)
b_x.insert(list(b_x.columns).index('Owner') + 1, 'OwnerEntityIDs', b_x['ProjectID'].map(lambda p: ids[p] or None))
wb = openpyxl.load_workbook(off / f'{B}.xlsx')
ws = wb['Data']
hdr = [c.value for c in ws[1]]
assert hdr == list(b_x.columns), 'column order differs from the official file'
order = b_x['ProjectID'].tolist()
for pid in sorted(NEW, key=order.index):              # top to bottom, so earlier inserts set later positions
    r = order.index(pid) + 2
    ws.insert_rows(r)
    row = b_x.iloc[r - 2]
    for c, name in enumerate(hdr, 1):
        cell = ws.cell(r, c)
        cell._style = copy.copy(ws.cell(r + 1, c)._style)
        v = row[name]
        cell.value = None if (v is None or (isinstance(v, float) and pd.isna(v))) else v
cp = wb['Copyright']
for row in cp.iter_rows():
    for cell in row:
        if isinstance(cell.value, str) and cell.value.startswith('File creation date:'):
            cell.value = 'File creation date: 2026/12/04'
            note = cp.cell(cell.row + 2, cell.column)
            assert note.value in (None, '')
            note.value = ('Corrected version, December 4, 2026: six rows that each hold the route or length of a whole '
                          'pipeline system, and that no other row covers, were left out of the first version of this '
                          'release. They are added back here, with the segment name "Full system/network info". '
                          'Nothing else changed.')
wb.save(out / f'{B}.xlsx')
print('done', len(b_x), 'rows')
