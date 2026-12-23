"""Run the gas summary notebook headless, optionally with the Dec 4 corrections, into an output dir.

usage: run_summary.py <out_dir> <corrected 0|1> [REGION_NAME ...]
"""
import json, os, sys
from pathlib import Path
import pandas as pd

HERE = Path(__file__).resolve().parents[1]  # 2026-q4-gas-pipelines/
NB = HERE / 'GGIT-pipelines-summary-sheets-Nov2026-release.ipynb'
CORR = HERE / 'corrected-2026-12-04' / 'corrections-2026-12-04.csv'
out, corrected, regions = Path(sys.argv[1]), sys.argv[2] == '1', sys.argv[3:] or ['Global']
out.mkdir(parents=True, exist_ok=True)
os.chdir(HERE); sys.path.insert(0, str(HERE))

PATCH = f'''
_corr = pd.read_csv({str(CORR)!r}, dtype=str, keep_default_na=False)
for _r in _corr.itertuples(index=False):
    _m = pipes_df_orig["ProjectID"].str.strip() == _r.ProjectID
    assert _m.sum() == 1 and pipes_df_orig.loc[_m, _r.Column].iloc[0] == _r.SheetValue, _r.ProjectID
    pipes_df_orig.loc[_m, _r.Column] = _r.CorrectedValue
print(f"applied {{len(_corr)}} corrections")
'''
cells = [''.join(c['source']) for c in json.load(open(NB))['cells'] if c['cell_type'] == 'code']
for region in regions:
    ns = {}
    for src in cells:
        lines = [l for l in src.splitlines() if not l.lstrip().startswith(('%', '!'))]
        src = '\n'.join(lines)
        if 'REGION_NAME = "Global"' in src:
            src = src.replace('REGION_NAME = "Global"', f'REGION_NAME = {region!r}')
            src = src.replace('OUTPUT_DIR = Path.cwd()', f'OUTPUT_DIR = Path({str(out)!r})')
        if corrected and 'info_ids = set(' in src:
            src = src.replace('info_ids = set(', PATCH + '\ninfo_ids = set(', 1)
        if 'display(' in src: ns.setdefault('display', lambda *a, **k: None)
        exec(compile(src, str(NB), 'exec'), ns)
    print('done', region, sorted(p.name for p in out.glob('*.xlsx')))
