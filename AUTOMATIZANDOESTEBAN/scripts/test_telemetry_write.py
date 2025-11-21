import json, os
from pathlib import Path
from datetime import datetime

HERE = Path(__file__).parent.parent
logs_dir = HERE / 'logs'
logs_dir.mkdir(parents=True, exist_ok=True)
telemetry_path = logs_dir / 'slicer_telemetry.jsonl'

sample = {
    'timestamp': datetime.utcnow().isoformat()+'Z',
    'oficina': 'TEST_OFFICE',
    'num_rows': 123,
    'num_questions': 10,
    'chart_count': 5,
    'file_size_bytes': 1024,
    'slicers_requested': True,
    'slicers_attempted': True,
    'reason_skipped': None
}
with open(telemetry_path, 'a', encoding='utf-8') as f:
    f.write(json.dumps(sample, ensure_ascii=False) + '\n')
print('Wrote sample telemetry to', telemetry_path)
print('--- last lines ---')
with open(telemetry_path, 'r', encoding='utf-8') as f:
    for line in f.readlines()[-5:]:
        print(line.strip())
