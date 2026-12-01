"""Configuracion desde variables de entorno (.env lo carga servidor_api.py).

Se lee en cada llamada, no al importar, para que el .env ya este cargado y las pruebas
puedan cambiar los valores.
"""
from __future__ import annotations

import os


def _texto(nombre: str, defecto: str = "") -> str:
    return os.getenv(nombre, defecto).strip()


def _lista(nombre: str, defecto: str) -> list[str]:
    return [v.strip().lower() for v in os.getenv(nombre, defecto).split(",") if v.strip()]


def cadena_conexion() -> str:
    return _texto("ASISTENCIAS_DB_CONNECTION_STRING")


def secreto_webhook() -> str:
    """Secret key del webhook tal como lo muestra Samsara (Base64)."""
    return _texto("ASISTENCIAS_WEBHOOK_SECRET")


def tolerancia_firma_segundos() -> int:
    return int(_texto("ASISTENCIAS_TOLERANCIA_FIRMA_SEGUNDOS", "600") or 600)


def plantilla_formulario_id() -> str:
    """formTemplate.id del formulario de asistencia; vacio acepta todos."""
    return _texto("ASISTENCIAS_FORM_TEMPLATE_ID")


def campo_tipo_id() -> str:
    """fields[].id del campo Entrada/Salida; si se define, tiene prioridad sobre la etiqueta."""
    return _texto("ASISTENCIAS_CAMPO_TIPO_ID")


def campo_tipo_etiqueta() -> str:
    return _texto("ASISTENCIAS_CAMPO_TIPO_ETIQUETA", "Tipo de registro").lower()


def valores_entrada() -> list[str]:
    return _lista("ASISTENCIAS_VALORES_ENTRADA", "Entrada")


def valores_salida() -> list[str]:
    return _lista("ASISTENCIAS_VALORES_SALIDA", "Salida")


def zona_horaria() -> str:
    return _texto("ASISTENCIAS_ZONA_HORARIA", "America/Mexico_City")


def conciliacion_minutos() -> int:
    """Cada cuantos minutos se concilia con /form-submissions/stream; 0 la desactiva."""
    return int(_texto("ASISTENCIAS_CONCILIACION_MINUTOS", "2") or 0)


def conciliacion_horas() -> int:
    """Horas hacia atras que revisa cada conciliacion."""
    return int(_texto("ASISTENCIAS_CONCILIACION_HORAS", "6") or 6)
