from typing import Optional


def wrap_legacy_generator(script_path: str, func_name: str = 'excel_exportar') -> Optional[object]:
    """Shim: devuelve None indicando que no existe un adaptador; el código llamador usa fallback."""
    return None
