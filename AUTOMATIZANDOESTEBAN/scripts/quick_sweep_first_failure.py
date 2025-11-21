"""
Genera iterativamente archivos usando el generador real y para en el primer N que produzca entradas [trash]/.
Guarda resultado definitivo en `scripts/sweep_results_repo.json`.
"""
import os, sys, zipfile, tempfile, shutil
from pathlib import Path
import pandas as pd
import importlib.util

ROOT = Path(__file__).parent.parent
SCRIPT = ROOT / 'Script de los formatos' / 'Generararchivoexcel_prueba.py'
BACKUP = Path('Informe_OFE_backup.xlsx')
OUT_JSON = Path(__file__).parent / 'sweep_results_repo.json'

if not SCRIPT.exists():
    print('ERROR: no se encontró el script generador:', SCRIPT); raise SystemExit(1)
if not BACKUP.exists():
    print('ERROR: no se encontró el backup:', BACKUP); raise SystemExit(1)

# ensure project root importable
proj_root = str(ROOT)
if proj_root not in sys.path:
    sys.path.insert(0, proj_root)

# shim for tools.generator_contract similar to real_threshold_sweep
import types
if 'tools.generator_contract' not in sys.modules:
    shim_mod = types.ModuleType('tools.generator_contract')
    from dataclasses import dataclass
    @dataclass
    class ExportParams:
        data: any
        output_path: str
        template_path: any = None
        meta: dict = None
        options: dict = None
    def excel_exporter_signature(fn=None):
        if fn is None:
            def _decorator(f):
                return f
            return _decorator
        return fn
    shim_mod.ExportParams = ExportParams
    shim_mod.excel_exporter_signature = excel_exporter_signature
    sys.modules['tools.generator_contract'] = shim_mod

spec = importlib.util.spec_from_file_location('mod_prueba', str(SCRIPT))
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
from tools.generator_contract import ExportParams

# load backup
xls = pd.ExcelFile(BACKUP)
sheet = 'Digitación' if 'Digitación' in xls.sheet_names else xls.sheet_names[0]
df = pd.read_excel(BACKUP, sheet)

# detect question columns
possible = set(['1','2','3','4','5','No Aplica'])
question_cols = []
for col in df.columns:
    vals = set(df[col].dropna().astype(str).unique())
    if vals.issubset(possible) or len(vals.intersection(possible))>=3:
        question_cols.append(col)

print('Detected', len(question_cols), 'question columns')

results = []

for n in range(1, len(question_cols)+1):
    out = f'TEST_Q_{n}.xlsx'
    preguntas = question_cols[:n]
    params = ExportParams(
        data=df,
        output_path=out,
        meta={'numerodepoblacion': len(df)*2, 'preguntas': preguntas, 'general': question_cols[0], 'comentarios': [], 'oficina':'TEST','proceso':'TEST','periodo':'2025','tipos_grafica':{}},
        options={}
    )
    try:
        print('Generating N=', n)
        mod.excel_exportar(params)
    except Exception as e:
        print('Generation error for', n, e)
        results.append((n, False, None))
        if os.path.exists(out): os.remove(out)
        continue
    try:
        with zipfile.ZipFile(out) as z:
            trash = any(nm.startswith('[trash]/') for nm in z.namelist())
            charts = len([nm for nm in z.namelist() if nm.startswith('xl/charts/')])
    except Exception as e:
        trash = True
        charts = 0
    results.append((n, not trash, charts))
    print(f'N={n}: trash={trash}, charts={charts}')
    if os.path.exists(out): os.remove(out)
    if trash:
        # save results
        import json
        with open(OUT_JSON, 'w', encoding='utf-8') as f:
            json.dump({'results':results,'first_failing':n,'charts':charts}, f, ensure_ascii=False, indent=2)
        print('First failing N=', n)
        raise SystemExit(0)

# if no failures
import json
with open(OUT_JSON, 'w', encoding='utf-8') as f:
    json.dump({'results':results,'first_failing':None}, f, ensure_ascii=False, indent=2)
print('No failures detected; results saved')
