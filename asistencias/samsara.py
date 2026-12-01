"""Cliente minimo de la API de Samsara para asistencias (usa SAMSARA_API_TOKEN o SAMSARA_TOKEN)."""
from __future__ import annotations

import os
from typing import Any

import requests

BASE_URL = "https://api.samsara.com"


def token() -> str:
    return (os.getenv("SAMSARA_API_TOKEN") or os.getenv("SAMSARA_TOKEN", "")).strip().removeprefix("Bearer ").strip()


def get(ruta: str, params: dict[str, Any] | None = None, timeout: int = 30) -> dict[str, Any]:
    t = token()
    if not t:
        raise RuntimeError("Falta SAMSARA_API_TOKEN o SAMSARA_TOKEN")
    respuesta = requests.get(
        f"{BASE_URL}{ruta}",
        params=params,
        headers={"Authorization": f"Bearer {t}", "Accept": "application/json"},
        timeout=timeout,
    )
    respuesta.raise_for_status()
    return respuesta.json()
