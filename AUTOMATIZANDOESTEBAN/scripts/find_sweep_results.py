import os
import json
from pathlib import Path

T = os.environ.get('TEMP') or os.environ.get('TMP') or '/tmp'
T = Path(T)
# search for sweep_results.json first
candidates = list(T.rglob('sweep_results.json'))
if candidates:
    # choose most recent
    cand = max(candidates, key=lambda p: p.stat().st_mtime)
    print(cand)
    raise SystemExit(0)

# else search for directories starting with sweep_
candidates_dirs = [p for p in T.iterdir() if p.is_dir() and p.name.startswith('sweep_')]
if candidates_dirs:
    # newest dir
    cand = max(candidates_dirs, key=lambda p: p.stat().st_mtime)
    # print any JSONs inside
    jsons = list(cand.rglob('*.json'))
    if jsons:
        js = max(jsons, key=lambda p: p.stat().st_mtime)
        print(js)
        raise SystemExit(0)
    print(cand)
    raise SystemExit(0)

# fallback: print nothing
print('')
