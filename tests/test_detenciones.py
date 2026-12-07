from datetime import datetime, timedelta, timezone
import unittest
from unittest import mock

import pytz

import detenciones

MX = pytz.timezone("America/Mexico_City")
AHORA = MX.localize(datetime(2026, 12, 7, 12, 0))
LAT, LON = 20.6, -100.4
LAT_LEJOS = 20.7


def iso(dt):
    return dt.astimezone(timezone.utc).isoformat().replace("+00:00", "Z")


def punto(dt, speed=0, lat=LAT):
    return {"time": iso(dt), "latitude": lat, "longitude": LON, "speedMilesPerHour": speed}


def fila(vehicle_id="1"):
    return {
        "Unidad": "TDR" + vehicle_id,
        "Estatus": "DETENIDO",
        "SamsaraVehicleId": vehicle_id,
        "GpsActual": punto(AHORA - timedelta(minutes=1)),
    }


def historial_simulado(puntos_por_id, paginas=1):
    """Devuelve el historial de la ventana pedida, repartido en `paginas` items por vehiculo."""

    def consultar(vehicle_ids, start_time, end_time, **_):
        items = []
        for vid in vehicle_ids:
            gps = [p for p in puntos_por_id.get(str(vid), [])
                   if start_time <= datetime.fromisoformat(p["time"].replace("Z", "+00:00")) <= end_time]
            tam = max(1, -(-len(gps) // paginas))
            for i in range(0, max(len(gps), 1), tam):
                items.append({"id": str(vid), "gps": gps[i:i + tam], "engineStates": [], "ecuSpeedMph": []})
        return detenciones.unir_historiales_por_vehiculo(items)

    return consultar


class UnirHistoriales(unittest.TestCase):
    def test_une_paginas_del_mismo_vehiculo_en_orden(self):
        t = AHORA
        items = [
            {"id": "1", "name": "A", "gps": [punto(t - timedelta(minutes=10))], "engineStates": []},
            {"id": "2", "gps": [punto(t)]},
            {"id": "1", "gps": [punto(t - timedelta(minutes=50))], "engineStates": [{"time": iso(t), "value": "Off"}]},
        ]
        unidos = {i["id"]: i for i in detenciones.unir_historiales_por_vehiculo(items)}
        self.assertEqual(len(unidos), 2)
        self.assertEqual(
            [p["time"] for p in unidos["1"]["gps"]],
            [iso(t - timedelta(minutes=50)), iso(t - timedelta(minutes=10))],
        )
        self.assertEqual(len(unidos["1"]["engineStates"]), 1)
        self.assertEqual(unidos["1"]["name"], "A")


class TramoFinal(unittest.TestCase):
    def test_inicio_encontrado_solo_con_punto_previo_en_movimiento(self):
        gps_actual = punto(AHORA)
        con_movimiento = [punto(AHORA - timedelta(minutes=40), speed=30), punto(AHORA - timedelta(minutes=30))]
        solo_detenido = [punto(AHORA - timedelta(minutes=30))]

        tramo = detenciones.calcular_tramo_final_detenido(con_movimiento, gps_actual, AHORA)
        self.assertTrue(tramo["inicio_encontrado"])
        self.assertEqual(tramo["minutos_detenido"], 30)

        tramo = detenciones.calcular_tramo_final_detenido(solo_detenido, gps_actual, AHORA)
        self.assertFalse(tramo["inicio_encontrado"])

    def test_punto_lejano_tambien_marca_inicio(self):
        gps = [punto(AHORA - timedelta(minutes=40), lat=LAT_LEJOS), punto(AHORA - timedelta(minutes=30))]
        tramo = detenciones.calcular_tramo_final_detenido(gps, punto(AHORA), AHORA)
        self.assertTrue(tramo["inicio_encontrado"])


class EnriquecerMinutosDetenido(unittest.TestCase):
    def calcular(self, puntos, paginas=1):
        rows = [fila()]
        with mock.patch.object(detenciones, "consultar_historial_gps",
                               side_effect=historial_simulado({"1": puntos}, paginas)), \
             mock.patch("builtins.print"):
            detenciones.enriquecer_minutos_detenido(rows, token="x", now_mx=AHORA)
        return rows[0]

    def test_caso_1904_historial_paginado_no_pierde_el_inicio(self):
        # En ruta hasta las 10:33, detenida desde entonces con GPS cada 2 min.
        inicio = AHORA - timedelta(minutes=87)
        puntos = [punto(inicio - timedelta(minutes=m), speed=40) for m in (6, 4, 2)]
        t = inicio
        while t <= AHORA:
            puntos.append(punto(t))
            t += timedelta(minutes=2)

        row = self.calcular(puntos, paginas=3)
        self.assertEqual(row["Minutos Detenido"], 87)
        self.assertEqual(row["Ventana Detenido"], "3h")

    def test_caso_1891_estacionada_con_gps_cada_hora(self):
        # Estacionada desde hace 2 dias, un punto por hora a los :50.
        puntos = [punto(AHORA - timedelta(minutes=10) - timedelta(hours=h)) for h in range(48)]
        row = self.calcular(puntos)
        self.assertEqual(row["Estatus"], "DETENIDO")
        self.assertEqual(row["Minutos Detenido"], 24 * 60)
        self.assertEqual(row["Ventana Detenido"], "24h")

    def test_gps_cada_hora_con_llegada_conocida(self):
        # Llego hace 5h10m (punto en movimiento antes) y luego reporta cada hora.
        llegada = AHORA - timedelta(hours=5, minutes=10)
        puntos = [punto(llegada - timedelta(minutes=5), speed=35)]
        puntos += [punto(llegada + timedelta(hours=h)) for h in range(6)]
        row = self.calcular(puntos)
        self.assertEqual(row["Minutos Detenido"], 310)
        self.assertEqual(row["Ventana Detenido"], "6h")

    def test_detencion_corta_se_confirma_en_la_primera_ventana(self):
        puntos = [punto(AHORA - timedelta(minutes=m), speed=30) for m in (40, 30, 25)]
        puntos += [punto(AHORA - timedelta(minutes=m)) for m in (20, 15, 10, 5, 1)]
        row = self.calcular(puntos)
        self.assertEqual(row["Minutos Detenido"], 20)
        self.assertEqual(row["Ventana Detenido"], "1h")


if __name__ == "__main__":
    unittest.main()
