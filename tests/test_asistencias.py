import base64
from datetime import date, datetime, time as hora
import hashlib
import hmac
import json
import os
import time
import unittest
from unittest import mock

from fastapi.testclient import TestClient

import api_telemetria as api
from asistencias import db, operadores, parser, seguridad, webhook

SECRETO = base64.b64encode(b"secreto-de-prueba").decode()
RUTA = webhook.RUTA


def firmar(cuerpo: bytes, ts: int | None = None, secreto: str = SECRETO) -> dict[str, str]:
    ts = str(ts if ts is not None else int(time.time()))
    firma = hmac.new(base64.b64decode(secreto), b"v1:" + ts.encode() + b":" + cuerpo, hashlib.sha256)
    return {"X-Samsara-Timestamp": ts, "X-Samsara-Signature": "v1=" + firma.hexdigest()}


def evento(tipo="Entrada", plantilla="tpl-1", enviado_por=None, event_id="evt-1"):
    return {
        "eventId": event_id,
        "eventType": "FormSubmitted",
        "orgId": 123,
        "webhookId": "wh-1",
        "data": {"form": {
            "id": "sub-1",
            "formTemplate": {"id": plantilla},
            "submittedBy": enviado_por or {"type": "driver", "id": "50752942"},
            "submittedAtTime": "2026-11-30T14:05:09Z",
            "location": {"latitude": 25.67, "longitude": -100.31},
            "geofence": {"id": "g-1", "name": "Base Monterrey", "address": "Av. X"},
            "fields": [
                {"id": "f-otro", "label": "Comentarios", "textValue": {"value": "ok"}},
                {"id": "f-tipo", "label": "Tipo de registro",
                 "multipleChoiceValue": {"value": tipo}},
            ],
        }},
    }


class AsistenciasTests(unittest.TestCase):
    def setUp(self):
        # Valores fijos: no deben depender del .env de quien corre las pruebas.
        self.env = mock.patch.dict(os.environ, {
            "ASISTENCIAS_WEBHOOK_SECRET": SECRETO,
            "ASISTENCIAS_TOLERANCIA_FIRMA_SEGUNDOS": "600",
            "ASISTENCIAS_FORM_TEMPLATE_ID": "",
            "ASISTENCIAS_CAMPO_TIPO_ID": "",
            "ASISTENCIAS_CAMPO_TIPO_ETIQUETA": "Tipo de registro",
            "ASISTENCIAS_VALORES_ENTRADA": "Entrada",
            "ASISTENCIAS_VALORES_SALIDA": "Salida",
            "ASISTENCIAS_ZONA_HORARIA": "America/Mexico_City",
        })
        self.env.start()
        self.cliente = TestClient(api.app)

    def tearDown(self):
        self.env.stop()

    # --- firma ---
    def test_firma_valida_e_invalida(self):
        cuerpo = b'{"a":1}'
        h = firmar(cuerpo, ts=1_000)
        ok = seguridad.verificar_firma(SECRETO, h["X-Samsara-Timestamp"], h["X-Samsara-Signature"], cuerpo, 600, ahora=1_100)
        self.assertTrue(ok)
        # Cuerpo alterado, timestamp viejo, secreto incorrecto o sin firma: se rechaza.
        self.assertFalse(seguridad.verificar_firma(SECRETO, "1000", h["X-Samsara-Signature"], b'{"a":2}', 600, ahora=1_100))
        self.assertFalse(seguridad.verificar_firma(SECRETO, "1000", h["X-Samsara-Signature"], cuerpo, 600, ahora=2_000))
        otro = base64.b64encode(b"otro").decode()
        self.assertFalse(seguridad.verificar_firma(otro, "1000", h["X-Samsara-Signature"], cuerpo, 600, ahora=1_100))
        self.assertFalse(seguridad.verificar_firma("", "1000", h["X-Samsara-Signature"], cuerpo, 600, ahora=1_100))
        self.assertFalse(seguridad.verificar_firma("no-es-base64!", "1000", "v1=x", cuerpo, 600, ahora=1_100))

    # --- parser ---
    def test_parsea_entrada_con_hora_local(self):
        a = parser.parsear_evento(evento("Entrada"))
        self.assertEqual((a.driver_id, a.tipo, a.form_submission_id), ("50752942", "ENTRADA", "sub-1"))
        self.assertEqual(a.ocurrio_utc, datetime(2026, 11, 30, 14, 5, 9))
        # 14:05 UTC = 08:05 en Ciudad de Mexico.
        self.assertEqual((a.fecha_local, a.hora_local), (date(2026, 11, 30), hora(8, 5, 9)))
        self.assertEqual((a.latitud, a.geocerca_nombre), (25.67, "Base Monterrey"))
        self.assertEqual(parser.parsear_evento(evento("SALIDA")).tipo, "SALIDA")

    def test_campo_tipo_por_id(self):
        with mock.patch.dict(os.environ, {"ASISTENCIAS_CAMPO_TIPO_ID": "f-tipo", "ASISTENCIAS_CAMPO_TIPO_ETIQUETA": "no existe"}):
            self.assertEqual(parser.parsear_evento(evento("Entrada")).tipo, "ENTRADA")

    def test_errores_y_eventos_ignorados(self):
        with self.assertRaises(parser.ErrorParseo):
            parser.parsear_evento(evento("Comida"))
        with self.assertRaises(parser.ErrorParseo):
            parser.parsear_evento(evento(enviado_por={"type": "user", "id": "9"}))
        with mock.patch.dict(os.environ, {"ASISTENCIAS_FORM_TEMPLATE_ID": "tpl-asistencia"}):
            with self.assertRaises(parser.Ignorado):
                parser.parsear_evento(evento(plantilla="tpl-inspeccion"))

    # --- operador nuevo: mpp_id de Samsara y nombre de TMW ---
    def test_datos_operador_de_samsara_y_tmw(self):
        conductor = {"id": "50752942", "username": "rodma ", "name": "RODMA"}
        with mock.patch.object(operadores, "_conductor_samsara", return_value=conductor), \
                mock.patch.object(operadores, "_nombre_tmw", return_value="MANUEL RODRIGUEZ") as tmw:
            self.assertEqual(operadores.datos_operador("50752942"), ("RODMA", "MANUEL RODRIGUEZ"))
        tmw.assert_called_once_with("RODMA")

    def test_datos_operador_sin_tmw_usa_nombre_de_samsara(self):
        conductor = {"username": "JIMMY", "name": "Jimmy Prueba"}
        with mock.patch.object(operadores, "_conductor_samsara", return_value=conductor), \
                mock.patch.object(operadores, "_nombre_tmw", side_effect=RuntimeError("sin TMW")):
            self.assertEqual(operadores.datos_operador("1"), ("JIMMY", "Jimmy Prueba"))

    def test_datos_operador_sin_samsara_no_truena(self):
        with mock.patch.object(operadores, "_conductor_samsara", side_effect=RuntimeError("429")):
            self.assertEqual(operadores.datos_operador("1"), (None, None))

    def test_operador_nuevo_se_crea_con_datos_y_existente_no_consulta(self):
        cursor = mock.Mock()
        cursor.fetchone.side_effect = [None, (7,)]  # no existe; OUTPUT INSERTED.id = 7
        with mock.patch.object(db.operadores, "datos_operador", return_value=("RODMA", "MANUEL RODRIGUEZ")):
            self.assertEqual(db._operador_id(cursor, "50752942"), 7)
        insert = cursor.execute.call_args_list[1].args
        self.assertIn("employee_number, name", insert[0])
        self.assertEqual(insert[1:], ("50752942", "RODMA", "MANUEL RODRIGUEZ"))

        cursor = mock.Mock()
        cursor.fetchone.return_value = (3,)
        with mock.patch.object(db.operadores, "datos_operador") as datos:
            self.assertEqual(db._operador_id(cursor, "50752942"), 3)
        datos.assert_not_called()

    # --- endpoint ---
    def _post(self, cuerpo: bytes, encabezados: dict[str, str]):
        return self.cliente.post(RUTA, content=cuerpo, headers={**encabezados, "Content-Type": "application/json"})

    def test_firma_invalida_responde_401_sin_tocar_bd(self):
        cuerpo = json.dumps(evento()).encode()
        with mock.patch.object(webhook.db, "guardar_crudo") as guardar:
            r = self._post(cuerpo, {"X-Samsara-Timestamp": str(int(time.time())), "X-Samsara-Signature": "v1=mala"})
        self.assertEqual(r.status_code, 401)
        guardar.assert_not_called()

    def test_no_pide_api_key_y_ping_no_se_guarda(self):
        cuerpo = json.dumps({"eventId": "p-1", "eventType": "Ping"}).encode()
        with mock.patch.object(webhook.db, "guardar_crudo") as guardar:
            r = self._post(cuerpo, firmar(cuerpo))
        self.assertEqual((r.status_code, r.json()), (200, {"received": True}))
        guardar.assert_not_called()

    def test_evento_nuevo_se_guarda_y_procesa_y_reintento_no(self):
        cuerpo = json.dumps(evento()).encode()
        with mock.patch.object(webhook.db, "guardar_crudo", return_value=True) as guardar, \
                mock.patch.object(webhook.db, "procesar_evento") as procesar:
            r = self._post(cuerpo, firmar(cuerpo))
        self.assertEqual(r.status_code, 200)
        guardar.assert_called_once()
        procesar.assert_called_once_with("evt-1")
        with mock.patch.object(webhook.db, "guardar_crudo", return_value=False), \
                mock.patch.object(webhook.db, "procesar_evento") as procesar:
            r = self._post(cuerpo, firmar(cuerpo))
        self.assertEqual(r.status_code, 200)
        procesar.assert_not_called()

    def test_error_de_bd_responde_500_para_que_samsara_reintente(self):
        cuerpo = json.dumps(evento()).encode()
        with mock.patch.object(webhook.db, "guardar_crudo", side_effect=RuntimeError("sin bd")):
            r = self._post(cuerpo, firmar(cuerpo))
        self.assertEqual(r.status_code, 500)

    def test_json_invalido_responde_400(self):
        cuerpo = b"no es json"
        self.assertEqual(self._post(cuerpo, firmar(cuerpo)).status_code, 400)


if __name__ == "__main__":
    unittest.main()
