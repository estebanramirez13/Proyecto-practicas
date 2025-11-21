import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))
from tools.slicer_injector import inject_slicers_into_existing_file
print('Calling injector...')
success, message = inject_slicers_into_existing_file('PRUEBA_REAL.xlsx', ['Oficina','Departamento'], 'TB', 'T+G')
print('Result:', success)
print(message)
