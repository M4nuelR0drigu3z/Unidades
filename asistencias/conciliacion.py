"""Conciliacion con GET /form-submissions/stream de Samsara.

El webhook FormSubmitted llega con varios minutos de retraso, desordenado y, si el endpoint esta
caido mas que los reintentos de Samsara, se pierde. La API REST tiene los envios casi al instante
y ademas trae la geocerca (el webhook no). Cada ciclo:

1. Procesa los eventos crudos que quedaron pendientes (p. ej. si la API se reinicio).
2. Envios que no estan en attendance_records: se guardan como evento crudo con
   event_id = "conciliacion-<id del envio>" y se procesan igual que los del webhook. Si despues
   llega el webhook del mismo envio, queda con estatus 'duplicado'.
3. Envios ya registrados sin coordenadas o sin geocerca: se completan con lo que traiga la API.
"""
from __future__ import annotations

from datetime import datetime, timedelta, timezone
import json
import logging
import threading
from typing import Any, Iterator

from . import config, db, samsara

log = logging.getLogger("asistencias")
PREFIJO_EVENTO = "conciliacion-"


def _envios_samsara(desde: datetime, plantilla_id: str) -> Iterator[dict[str, Any]]:
    params: dict[str, Any] = {
        "startTime": desde.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "formTemplateIds": plantilla_id,
    }
    while True:
        respuesta = samsara.get("/form-submissions/stream", params)
        yield from respuesta.get("data") or []
        paginacion = respuesta.get("pagination") or {}
        if not paginacion.get("hasNextPage") or not paginacion.get("endCursor"):
            return
        params["after"] = paginacion["endCursor"]


def evento_de_envio(envio: dict[str, Any]) -> dict[str, Any]:
    """Envuelve un envio de la API REST con la forma del payload del webhook."""
    return {
        "eventId": PREFIJO_EVENTO + envio["id"],
        "eventType": "FormSubmitted",
        "webhookId": "conciliacion",
        "data": {"form": envio},
    }


def conciliar(horas: int | None = None, ahora: datetime | None = None) -> dict[str, int]:
    plantilla_id = config.plantilla_formulario_id()
    if not plantilla_id:
        raise RuntimeError("La conciliacion necesita ASISTENCIAS_FORM_TEMPLATE_ID")
    ahora = ahora or datetime.now(timezone.utc)
    desde = ahora - timedelta(hours=horas or config.conciliacion_horas())
    resumen = {"pendientes": 0, "recuperados": 0, "completados": 0}

    for event_id in db.eventos_pendientes():
        db.procesar_evento(event_id)
        resumen["pendientes"] += 1

    # La API filtra por fecha de actualizacion; un envio editado puede ser mas viejo que "desde".
    registrados = db.envios_registrados((desde - timedelta(days=7)).replace(tzinfo=None))
    for envio in _envios_samsara(desde, plantilla_id):
        envio_id = envio.get("id")
        if not envio_id or envio.get("status", "completed") != "completed":
            continue
        if envio_id not in registrados:
            evento = evento_de_envio(envio)
            if db.guardar_crudo(evento, json.dumps(evento, ensure_ascii=False)):
                db.procesar_evento(evento["eventId"])
                resumen["recuperados"] += 1
                log.info("Asistencia recuperada por conciliacion: envio %s", envio_id)
            continue
        tiene_coordenadas, tiene_geocerca = registrados[envio_id]
        ubicacion = envio.get("location") or {}
        geocerca = envio.get("geofence") or {}
        falta = (not tiene_coordenadas and ubicacion.get("latitude") is not None) or (
            not tiene_geocerca and geocerca.get("id")
        )
        if falta and db.completar_ubicacion(
            envio_id, ubicacion.get("latitude"), ubicacion.get("longitude"),
            geocerca.get("id"), geocerca.get("name"),
        ):
            resumen["completados"] += 1
    return resumen


def periodicamente(intervalo_segundos: int, detener: threading.Event) -> None:
    """Hilo de la API: el primer ciclo revisa 24 h (cubre un reinicio); despues, la ventana normal."""
    horas = max(24, config.conciliacion_horas())
    while not detener.is_set():
        try:
            resumen = conciliar(horas)
            if resumen["recuperados"] or resumen["completados"] or resumen["pendientes"]:
                log.info("Conciliacion de asistencias: %s", resumen)
        except Exception:
            log.exception("Error en la conciliacion de asistencias")
        horas = None
        detener.wait(intervalo_segundos)
