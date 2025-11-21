"""
Determinar el umbral real de "preguntas" (columns) que provoca archivos [trash]/
Usa el generador real `Generararchivoexcel_prueba.py` y el `Informe_OFE_backup.xlsx` como fuente de datos.

Resultado: imprime el número máximo de preguntas que NO generan [trash]/ y el mínimo que SÍ lo hace.
"""
import os, sys, zipfile, tempfile, shutil
from pathlib import Path
import pandas as pd

# Paths
ROOT = Path(__file__).parent.parent
SCRIPT = ROOT / 'Script de los formatos' / 'Generararchivoexcel_prueba.py'
BACKUP = Path('Informe_OFE_backup.xlsx')

if not SCRIPT.exists():
    print('ERROR: no se encontró el script generador:', SCRIPT)
    raise SystemExit(1)
if not BACKUP.exists():
    print('ERROR: no se encontró el backup:', BACKUP)
    raise SystemExit(1)

# Import module dynamically
import importlib.util
spec = importlib.util.spec_from_file_location('mod_prueba', str(SCRIPT))
mod = importlib.util.module_from_spec(spec)
# ensure project root is importable so `import tools` works inside the generator
proj_root = str(ROOT)
if proj_root not in sys.path:
    sys.path.insert(0, proj_root)

# Provide a compatibility shim for tools.generator_contract so the generator
# module's decorator import doesn't fail when loaded dynamically. The real
# package in the project is inconsistent for decorator signature; create a
# simple shim that provides ExportParams and a decorator that returns the
# original function.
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
        # If used as @excel_exporter_signature without calling, Python will
        # pass the function as the first argument; handle both usages.
        if fn is None:
            def _decorator(f):
                return f
            return _decorator
        return fn
    shim_mod.ExportParams = ExportParams
    shim_mod.excel_exporter_signature = excel_exporter_signature
    sys.modules['tools.generator_contract'] = shim_mod
spec.loader.exec_module(mod)
from tools.generator_contract import ExportParams

# Read data from backup workbook: prefer sheet 'Digitación' or first sheet
xls = pd.ExcelFile(BACKUP)
sheet = 'Digitación' if 'Digitación' in xls.sheet_names else xls.sheet_names[0]
df = pd.read_excel(BACKUP, sheet)
print(f'Loaded sheet "{sheet}" with shape {df.shape}')

# Detect candidate pregunta columns (values 1-5 or similar)
possible = set(['1','2','3','4','5','No Aplica'])
question_cols = []
for col in df.columns:
    vals = set(df[col].dropna().astype(str).unique())
    if vals.issubset(possible) or len(vals.intersection(possible))>=3:
        question_cols.append(col)

print('Detected', len(question_cols), 'question columns')
if len(question_cols)==0:
    print('No question columns found; aborting')
    raise SystemExit(1)

# Helper: generate with first N questions and test for [trash]/ presence
TMP_DIR = Path(tempfile.mkdtemp(prefix='sweep_'))
print('Using tmp dir', TMP_DIR)

# Also write a copy of results to a deterministic path inside the repo so we can
# read it reliably after the run.
OUT_JSON_REPO = Path(__file__).parent / 'sweep_results_repo.json'
if OUT_JSON_REPO.exists():
    try:
        OUT_JSON_REPO.unlink()
    except Exception:
        pass

results = []

def has_trash(xlsx_path):
    try:
        with zipfile.ZipFile(xlsx_path) as z:
            return any(n.startswith('[trash]/') for n in z.namelist()), len([n for n in z.namelist() if n.startswith('xl/charts/')])
    except Exception:
        return True, 0

# Binary-search-like sweep between low=1 and high=len(question_cols)
low=1
high=len(question_cols)
max_working=0
min_failing=None

# First quick checks at boundaries
for n in (1, min(5, high), max(10, high//4), high//2, high-1, high):
    n = int(n)
    if n<1 or n>high:
        continue
    out = f'TEST_REAL_{n}.xlsx'
    preguntas = question_cols[:n]
    params = ExportParams(
        data=df[ [c for c in df.columns if c not in [] ] ],
        output_path=out,
        meta={'numerodepoblacion': len(df)*2, 'preguntas': preguntas, 'general': question_cols[0], 'comentarios': [], 'oficina':'TEST','proceso':'TEST','periodo':'2025','tipos_grafica':{}},
        options={}
    )
    try:
        mod.excel_exportar(params)
    except Exception as e:
        print('Generation error for', n, e)
        results.append((n, False, None))
        continue
    trash, charts = has_trash(out)
    results.append((n, not trash, charts))
    print(f'N={n}: trash={trash}, charts={charts}, file={out}')
    if os.path.exists(out): os.remove(out)

# If we have any failing and working entries, refine around boundary
working_ns = [r[0] for r in results if r[1]]
failing_ns = [r[0] for r in results if not r[1]]
if working_ns:
    max_working = max(working_ns)
if failing_ns:
    min_failing = min(failing_ns)

# If not decisive, run linear from 1..high
if min_failing is None:
    for n in range(1, high+1):
        out = f'TEST_REAL_{n}.xlsx'
        preguntas = question_cols[:n]
        params = ExportParams(
            data=df,
            output_path=out,
            meta={'numerodepoblacion': len(df)*2, 'preguntas': preguntas, 'general': question_cols[0], 'comentarios': [], 'oficina':'TEST','proceso':'TEST','periodo':'2025','tipos_grafica':{}},
            options={}
        )
        try:
            mod.excel_exportar(params)
        except Exception as e:
            print('Generation error for', n, e)
            results.append((n, False, None))
            continue
        trash, charts = has_trash(out)
        results.append((n, not trash, charts))
        print(f'N={n}: trash={trash}, charts={charts}')
        if os.path.exists(out): os.remove(out)
        if not trash and n>max_working:
            max_working=n
        if trash and min_failing is None:
            min_failing=n
            break

print('\nSweep results summary:')
print('max_working (no trash):', max_working)
print('min_failing (first with trash):', min_failing)
print('\nSample results:')
for r in results[:50]:
    print(r)

# Save results
import json
with open(TMP_DIR / 'sweep_results.json','w',encoding='utf-8') as f:
    json.dump({'results':results,'max_working':max_working,'min_failing':min_failing},f,ensure_ascii=False,indent=2)

print('\nSaved sweep results to', TMP_DIR / 'sweep_results.json')
# write a copy into the repository for easier access
try:
    with open(OUT_JSON_REPO, 'w', encoding='utf-8') as f2:
        json.dump({'results':results,'max_working':max_working,'min_failing':min_failing}, f2, ensure_ascii=False, indent=2)
    print('Also saved copy to', OUT_JSON_REPO)
except Exception as e:
    print('Could not save repo copy:', e)
print('Done')
