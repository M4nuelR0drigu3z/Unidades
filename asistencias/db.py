"""Acceso a la base de asistencias (SQL Server, esquema asistencias; ver asistencias/sql)."""
from __future__ import annotations

from contextlib import contextmanager
import json
import logging
from typing import Any

from . import config, operadores
from .parser import Asistencia, ErrorParseo, Ignorado, parsear_evento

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


def _marca_anomalia(cursor, operador_id: int, a: Asistencia) -> str | None:
    """Marca (sin bloquear) cuando el registro previo del operador es del mismo tipo."""
    cursor.execute(
        "SELECT TOP 1 record_type FROM asistencias.attendance_records "
        "WHERE operator_id = ? AND occurred_at <= ? ORDER BY occurred_at DESC, id DESC",
        operador_id, a.ocurrio_utc,
    )
    previo = cursor.fetchone()
    if previo and previo[0] == a.tipo:
        return f"{a.tipo}_DUPLICADA"
    if not previo and a.tipo == "SALIDA":
        return "SALIDA_SIN_ENTRADA"
    return None


def procesar_evento(event_id: str) -> None:
    """Convierte un evento crudo en registro de asistencia. Nunca lanza excepciones."""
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

            operador_id = _operador_id(cursor, a.driver_id)
            marca = _marca_anomalia(cursor, operador_id, a)
            cursor.execute(
                "INSERT INTO asistencias.attendance_records (event_id, operator_id, form_submission_id, "
                "record_type, occurred_at, local_date, local_time, timezone, latitude, longitude, "
                "geofence_id, geofence_name, address, flags) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                event_id, operador_id, a.form_submission_id, a.tipo, a.ocurrio_utc,
                a.fecha_local, a.hora_local, a.zona_horaria, a.latitud, a.longitud,
                a.geocerca_id, a.geocerca_nombre, a.direccion, marca,
            )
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
