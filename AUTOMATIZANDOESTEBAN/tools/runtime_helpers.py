import json
import os
import logging
import tempfile
from typing import Any

logger = logging.getLogger(__name__)


def escribir_log_ejecucion(payload: dict[str, Any]) -> None:
    """Escribe un registro JSON-line en logs/execution_log.jsonl (crea carpeta si no existe)."""
    try:
        logs_dir = os.path.join(os.getcwd(), 'logs')
        os.makedirs(logs_dir, exist_ok=True)
        path = os.path.join(logs_dir, 'execution_log.jsonl')
        with open(path, 'a', encoding='utf-8') as f:
            f.write(json.dumps(payload, default=str, ensure_ascii=False) + '\n')
    except Exception as e:
        logger.exception('No se pudo escribir log de ejecución: %s', e)


def probe_xlwings_available(timeout_seconds: int = 5) -> bool:
    """Prueba si xlwings + Excel puede instanciarse en este equipo.
    Devuelve True si se puede crear una App sin excepción.
    """
    try:
        import xlwings as xw  # type: ignore
        try:
            app = xw.App(visible=False, add_book=False)
            try:
                app.quit()
            except Exception:
                pass
            return True
        except Exception:
            return False
    except Exception:
        return False
