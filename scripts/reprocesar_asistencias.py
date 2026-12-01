"""Reprocesa eventos de asistencia pendientes (o con error con --errores).

Uso (desde la raiz del repo):
    python scripts\\reprocesar_asistencias.py [--errores]
"""
from pathlib import Path
import sys

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

from dotenv import load_dotenv  # noqa: E402

load_dotenv(RAIZ / ".env")

from asistencias import db  # noqa: E402

if __name__ == "__main__":
    ids = db.eventos_pendientes(incluir_errores="--errores" in sys.argv)
    for event_id in ids:
        db.procesar_evento(event_id)
    print(f"Eventos reprocesados: {len(ids)}")
