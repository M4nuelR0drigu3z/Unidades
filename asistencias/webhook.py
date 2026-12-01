"""POST /telemetria/webhooks/samsara/asistencias: recibe FormSubmitted de Samsara.

No usa X-API-Key: Samsara firma cada peticion (X-Samsara-Signature) con el secret del webhook.
Responde en milisegundos (Samsara exige < 10 s): guarda el evento crudo y lo procesa despues.
"""
from __future__ import annotations

import json
import logging

from fastapi import APIRouter, BackgroundTasks, Request, Response

from . import config, db
from .seguridad import verificar_firma

log = logging.getLogger("asistencias")
router = APIRouter()
RUTA = "/telemetria/webhooks/samsara/asistencias"


@router.post(RUTA, include_in_schema=False)
async def webhook_asistencias(request: Request, tareas: BackgroundTasks):
    cuerpo = await request.body()
    if not verificar_firma(
        config.secreto_webhook(),
        request.headers.get("X-Samsara-Timestamp", ""),
        request.headers.get("X-Samsara-Signature", ""),
        cuerpo,
        config.tolerancia_firma_segundos(),
    ):
        log.warning("Webhook de asistencias con firma invalida")
        return Response(status_code=401)

    try:
        evento = json.loads(cuerpo)
        event_id = evento["eventId"]
    except (ValueError, KeyError, TypeError):
        return Response(status_code=400)

    # Ping (boton "Test" de Samsara) y otros tipos: se confirman sin guardar.
    if evento.get("eventType") != "FormSubmitted":
        return {"received": True}

    try:
        es_nuevo = db.guardar_crudo(evento, cuerpo.decode("utf-8"))
    except Exception:
        # 500 => Samsara reintenta (hasta 5 veces con backoff).
        log.exception("No se pudo guardar el evento de asistencia %s", event_id)
        return Response(status_code=500)

    if es_nuevo:
        tareas.add_task(db.procesar_evento, event_id)
    return {"received": True}
