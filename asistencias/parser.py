"""Extrae los datos de asistencia del payload FormSubmitted de Samsara (Beta)."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, time
from typing import Any

import pytz

from . import config


class ErrorParseo(Exception):
    pass


class Ignorado(Exception):
    """El evento es valido pero no corresponde al formulario de asistencia."""


@dataclass
class Asistencia:
    driver_id: str
    form_submission_id: str | None
    tipo: str  # ENTRADA | SALIDA
    ocurrio_utc: datetime  # sin tzinfo, en UTC
    fecha_local: date
    hora_local: time
    zona_horaria: str
    latitud: float | None
    longitud: float | None
    geocerca_id: str | None
    geocerca_nombre: str | None
    direccion: str | None


def _valor_campo(campo: dict[str, Any]) -> Any:
    """Valor de un campo sin importar su tipo (xxxValue.value)."""
    for llave, valor in campo.items():
        if llave.endswith("Value") and isinstance(valor, dict) and "value" in valor:
            return valor["value"]
    return None


def _como_texto(valor: Any) -> str | None:
    if isinstance(valor, list):
        valor = valor[0] if valor else None
    return None if valor is None else str(valor).strip()


def _tipo_registro(campos: list[dict[str, Any]]) -> str:
    campo_id, etiqueta = config.campo_tipo_id(), config.campo_tipo_etiqueta()
    for campo in campos:
        # Por id si esta configurado (mas estable); si no, por label (no todos los campos lo traen).
        if campo_id:
            coincide = campo.get("id") == campo_id
        else:
            coincide = str(campo.get("label", "")).strip().lower() == etiqueta
        if coincide:
            texto = (_como_texto(_valor_campo(campo)) or "").lower()
            if texto in config.valores_entrada():
                return "ENTRADA"
            if texto in config.valores_salida():
                return "SALIDA"
            raise ErrorParseo(f"Valor de tipo no reconocido: {texto!r}")
    raise ErrorParseo(
        f"No se encontro el campo de tipo de registro ({campo_id or etiqueta!r}) en el formulario"
    )


def parsear_evento(evento: dict[str, Any]) -> Asistencia:
    if evento.get("eventType") != "FormSubmitted":
        raise Ignorado(f"eventType {evento.get('eventType')}")
    formulario = (evento.get("data") or {}).get("form")
    if not formulario:
        raise ErrorParseo("Payload sin data.form")

    plantilla_id = (formulario.get("formTemplate") or {}).get("id")
    plantilla_esperada = config.plantilla_formulario_id()
    if plantilla_esperada and plantilla_id != plantilla_esperada:
        raise Ignorado(f"formTemplate {plantilla_id}")

    enviado_por = formulario.get("submittedBy") or {}
    driver_id = enviado_por.get("id")
    if enviado_por.get("type") != "driver" or not driver_id:
        raise ErrorParseo(f"submittedBy no es un conductor: {enviado_por}")

    enviado = formulario.get("submittedAtTime")
    if not enviado:
        raise ErrorParseo("Falta submittedAtTime")
    ocurrio = datetime.fromisoformat(enviado.replace("Z", "+00:00"))
    if ocurrio.tzinfo is None:
        ocurrio = pytz.utc.localize(ocurrio)
    zona = config.zona_horaria()
    local = ocurrio.astimezone(pytz.timezone(zona))

    ubicacion = formulario.get("location") or {}
    geocerca = formulario.get("geofence") or {}
    return Asistencia(
        driver_id=str(driver_id),
        form_submission_id=formulario.get("id"),
        tipo=_tipo_registro(formulario.get("fields") or []),
        ocurrio_utc=ocurrio.astimezone(pytz.utc).replace(tzinfo=None),
        fecha_local=local.date(),
        hora_local=local.time().replace(microsecond=0),
        zona_horaria=zona,
        latitud=ubicacion.get("latitude"),
        longitud=ubicacion.get("longitude"),
        geocerca_id=geocerca.get("id"),
        geocerca_nombre=geocerca.get("name"),
        direccion=geocerca.get("address"),
    )
