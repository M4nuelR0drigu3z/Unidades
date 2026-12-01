"""Concilia a mano las asistencias con /form-submissions/stream de Samsara.

La API ya lo hace sola cada ASISTENCIAS_CONCILIACION_MINUTOS; este script sirve para recuperar
un periodo mas largo (p. ej. despues de una caida del servidor).

Uso (desde la raiz del repo):
    python scripts\\conciliar_asistencias.py [--horas 72]
"""
import argparse
import logging
from pathlib import Path
import sys

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

from dotenv import load_dotenv  # noqa: E402

load_dotenv(RAIZ / ".env")

from asistencias import conciliacion  # noqa: E402

if __name__ == "__main__":
    argumentos = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    argumentos.add_argument("--horas", type=int, default=24, help="Horas hacia atras (24)")
    horas = argumentos.parse_args().horas
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    print(conciliacion.conciliar(horas))
