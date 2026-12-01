"""Acceso a la base de asistencias (SQL Server, esquema asistencias; ver asistencias/sql)."""
from __future__ import annotations

from contextlib import contextmanager
import json
import logging
from typing import Any

from . import config, operadores
from .parser import ErrorParseo, Ignorado, parsear_evento

log = logging.getLogger("asistencias")


@contextmanager
def conectar():
    import pyodbc

    cadena = config.cadena_conexion()
    if not cadena:
        raise RuntimeError("Falta ASISTENCIAS_DB_CONNECTION_STRING")
    conexion = pyodbc.connect(cadena, autocommit=False, timeout=15)
    try:
        yield conexion
    finally:
        conexion.close()


def guardar_crudo(evento: dict[str, Any], cuerpo: str) -> bool:
    """Guarda el payload crudo. Regresa False si el event_id ya existia (reintento de Samsara)."""
    import pyodbc

    with conectar() as conexion:
        cursor = conexion.cursor()
        cursor.execute(
            "SELECT 1 FROM asistencias.webhook_events_raw WHERE event_id = ?", evento["eventId"]
        )
        if cursor.fetchone():
            return False
        try:
            cursor.execute(
                "INSERT INTO asistencias.webhook_events_raw (event_id, event_type, org_id, webhook_id, payload) "
                "VALUES (?, ?, ?, ?, ?)",
                evento["eventId"],
                evento.get("eventType", "unknown"),
                str(evento["orgId"]) if evento.get("orgId") is not None else None,
                evento.get("webhookId"),
                cuerpo,
            )
            conexion.commit()
        except pyodbc.IntegrityError:
            # Dos reintentos del mismo evento al mismo tiempo: el otro ya lo guardo.
            conexion.rollback()
            return False
        return True


def _marcar_estatus(cursor, event_id: str, estatus: str, error: str | None = None) -> None:
    cursor.execute(
        "UPDATE asistencias.webhook_events_raw SET status = ?, error = ?, processed_at = SYSUTCDATETIME() "
        "WHERE event_id = ?",
        estatus, error, event_id,
    )


def _operador_id(cursor, driver_id: str) -> int:
    """Id del operador; si es nuevo, lo crea con su mpp_id (employee_number) y nombre de TMW."""
    cursor.execute("SELECT id FROM asistencias.operators WHERE samsara_driver_id = ?", driver_id)
    fila = cursor.fetchone()
    if fila:
        return fila[0]
    mpp_id, nombre = operadores.datos_operador(driver_id)
    cursor.execute(
        "INSERT INTO asistencias.operators (samsara_driver_id, employee_number, name) "
        "OUTPUT INSERTED.id VALUES (?, ?, ?)",
        driver_id, mpp_id, nombre,
    )
    return cursor.fetchone()[0]


# Flags de todo el historial del operador, en orden de submittedAtTime (no de llegada): un evento
# que llega tarde o desordenado corrige las marcas de los registros vecinos.
#   ENTRADA_DUPLICADA / SALIDA_DUPLICADA: el registro anterior del operador es del mismo tipo.
#   SALIDA_SIN_ENTRADA: la primera marca del operador es una salida.
#   SIN_UBICACION: el celular no envio coordenadas.
SQL_RECALCULAR_FLAGS = """
WITH r AS (
    SELECT flags, record_type, latitude,
           LAG(record_type) OVER (PARTITION BY operator_id ORDER BY occurred_at, id) AS previo
    FROM asistencias.attendance_records
    WHERE operator_id = ?
)
UPDATE r SET flags = STUFF(
      CASE WHEN previo = record_type THEN ',' + record_type + '_DUPLICADA'
           WHEN previo IS NULL AND record_type = 'SALIDA' THEN ',SALIDA_SIN_ENTRADA'
           ELSE '' END
    + CASE WHEN latitude IS NULL THEN ',SIN_UBICACION' ELSE '' END,
    1, 1, '')
"""


def recalcular_flags(cursor, operador_id: int) -> None:
    cursor.execute(SQL_RECALCULAR_FLAGS, operador_id)


def _envio_registrado(cursor, form_submission_id: str | None) -> bool:
    if not form_submission_id:
        return False
    cursor.execute(
        "SELECT 1 FROM asistencias.attendance_records WHERE form_submission_id = ?", form_submission_id
    )
    return cursor.fetchone() is not None


def procesar_evento(event_id: str) -> None:
    """Convierte un evento crudo en registro de asistencia. Nunca lanza excepciones.

    El mismo envio puede llegar por el webhook y por la conciliacion (eventos distintos); el
    segundo queda con estatus 'duplicado'.
    """
    import pyodbc

    try:
        with conectar() as conexion:
            cursor = conexion.cursor()
            cursor.execute(
                "SELECT payload FROM asistencias.webhook_events_raw WHERE event_id = ?", event_id
            )
            fila = cursor.fetchone()
            if not fila:
                return
            try:
                a = parsear_evento(json.loads(fila[0]))
            except Ignorado as e:
                _marcar_estatus(cursor, event_id, "ignorado", str(e))
                conexion.commit()
                return
            except (ErrorParseo, ValueError, KeyError) as e:
                _marcar_estatus(cursor, event_id, "error", str(e))
                conexion.commit()
                return

            if _envio_registrado(cursor, a.form_submission_id):
                _marcar_estatus(cursor, event_id, "duplicado", f"Envio {a.form_submission_id} ya registrado")
                conexion.commit()
                return

            operador_id = _operador_id(cursor, a.driver_id)
            try:
                cursor.execute(
                    "INSERT INTO asistencias.attendance_records (event_id, operator_id, form_submission_id, "
                    "record_type, occurred_at, local_date, local_time, timezone, latitude, longitude, "
                    "geofence_id, geofence_name, address) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    event_id, operador_id, a.form_submission_id, a.tipo, a.ocurrio_utc,
                    a.fecha_local, a.hora_local, a.zona_horaria, a.latitud, a.longitud,
                    a.geocerca_id, a.geocerca_nombre, a.direccion,
                )
            except pyodbc.IntegrityError:
                # Webhook y conciliacion insertaron el mismo envio al mismo tiempo (UQ_attendance_submission).
                conexion.rollback()
                _marcar_estatus(cursor, event_id, "duplicado", f"Envio {a.form_submission_id} ya registrado")
                conexion.commit()
                return
            recalcular_flags(cursor, operador_id)
            _marcar_estatus(cursor, event_id, "procesado")
            conexion.commit()
    except Exception:  # queda pendiente; se reintenta con scripts/reprocesar_asistencias.py
        log.exception("Error procesando evento de asistencia %s", event_id)


def eventos_pendientes(incluir_errores: bool = False) -> list[str]:
    estatus = ("pendiente", "error") if incluir_errores else ("pendiente",)
    marcas = ",".join("?" * len(estatus))
    with conectar() as conexion:
        cursor = conexion.cursor()
        cursor.execute(
            f"SELECT event_id FROM asistencias.webhook_events_raw WHERE status IN ({marcas}) "
            "ORDER BY received_at",
            *estatus,
        )
        return [r[0] for r in cursor.fetchall()]


def envios_registrados(desde_utc) -> dict[str, tuple[bool, bool]]:
    """form_submission_id -> (tiene coordenadas, tiene geocerca) de los registros desde esa fecha."""
    with conectar() as conexion:
        cursor = conexion.cursor()
        cursor.execute(
            "SELECT form_submission_id, latitude, geofence_id FROM asistencias.attendance_records "
            "WHERE occurred_at >= ? AND form_submission_id IS NOT NULL",
            desde_utc,
        )
        return {r[0]: (r[1] is not None, r[2] is not None) for r in cursor.fetchall()}


def completar_ubicacion(form_submission_id: str, latitud, longitud, geocerca_id, geocerca_nombre) -> bool:
    """Llena solo lo que falte (coordenadas, geocerca) y recalcula los flags del operador."""
    with conectar() as conexion:
        cursor = conexion.cursor()
        cursor.execute(
            "UPDATE asistencias.attendance_records SET "
            "latitude = COALESCE(latitude, ?), longitude = COALESCE(longitude, ?), "
            "geofence_id = COALESCE(geofence_id, ?), geofence_name = COALESCE(geofence_name, ?) "
            "OUTPUT INSERTED.operator_id WHERE form_submission_id = ?",
            latitud, longitud, geocerca_id, geocerca_nombre, form_submission_id,
        )
        fila = cursor.fetchone()
        if not fila:
            return False
        recalcular_flags(cursor, fila[0])
        conexion.commit()
        return True
