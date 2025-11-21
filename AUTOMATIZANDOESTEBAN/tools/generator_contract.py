from dataclasses import dataclass
from typing import Any, Dict, Optional


@dataclass
class ExportParams:
    data: Any
    output_path: str
    template_path: Optional[str] = None
    meta: Dict[str, Any] = None
    options: Dict[str, Any] = None

def excel_exporter_signature(func):
    """Decorador para marcar funciones exportadoras de Excel."""
    return func
