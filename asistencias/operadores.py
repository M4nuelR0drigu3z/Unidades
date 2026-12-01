"""Datos de un operador nuevo: usuario de Samsara (= mpp_id de TMW) y nombre completo de TMW.

Solo se consulta la primera vez que aparece un operador. Si Samsara o TMW no responden, regresa
lo que tenga (o nada) y el operador se crea igual; el registro de asistencia no se pierde.
"""
from __future__ import annotations

import logging
import os
from urllib.parse import quote

import requests

log = logging.getLogger("asistencias")
SAMSARA_BASE_URL = "https://api.samsara.com"
LARGO_NOMBRE = 100  # operators.name NVARCHAR(100)
LARGO_MPP_ID = 35  # operators.employee_number NVARCHAR(35)


def _token_samsara() -> str:
    return (os.getenv("SAMSARA_API_TOKEN") or os.getenv("SAMSARA_TOKEN", "")).strip().removeprefix("Bearer ").strip()


def _conductor_samsara(driver_id: str) -> dict:
    token = _token_samsara()
    if not token:
        raise RuntimeError("Falta SAMSARA_API_TOKEN o SAMSARA_TOKEN")
    respuesta = requests.get(
        f"{SAMSARA_BASE_URL}/fleet/drivers/{quote(driver_id, safe='')}",
        headers={"Authorization": f"Bearer {token}", "Accept": "application/json"},
        timeout=10,
    )
    respuesta.raise_for_status()
    return respuesta.json().get("data") or {}


def _nombre_tmw(mpp_id: str) -> str | None:
    import catalogo_unidades

    return (catalogo_unidades.operadores_con_cache().get(mpp_id) or {}).get("nombre") or None


def datos_operador(driver_id: str) -> tuple[str | None, str | None]:
    """(mpp_id, nombre) del conductor de Samsara; None en lo que no se pudo obtener."""
    try:
        conductor = _conductor_samsara(driver_id)
    except Exception:
        log.warning("No se pudo consultar en Samsara el conductor %s", driver_id, exc_info=True)
        return None, None
    mpp_id = str(conductor.get("username") or "").strip().upper()[:LARGO_MPP_ID] or None
    nombre = None
    if mpp_id:
        try:
            nombre = _nombre_tmw(mpp_id)
        except Exception:
            log.warning("No se pudo leer el nombre de %s en TMW", mpp_id, exc_info=True)
    # Sin TMW, el nombre de Samsara (suele ser el mismo usuario, p. ej. "RODMA").
    nombre = nombre or str(conductor.get("name") or "").strip() or None
    return mpp_id, nombre[:LARGO_NOMBRE] if nombre else None
