# Asistencias de operadores (webhook de Samsara)

Los operadores registran su entrada y salida con un formulario de la Driver App de Samsara. Cada
envío llega a la API como un evento `FormSubmitted` y se guarda en SQL Server: quién, cuándo
(UTC y hora local), dónde (coordenadas y geocerca) y si es entrada o salida. Un operador puede
tener varias entradas y salidas en el mismo día.

```
Driver App -> formulario -> Samsara (FormSubmitted)
  -> POST https://telemetria.tdr.com.mx/telemetria/webhooks/samsara/asistencias
  -> valida la firma -> guarda el evento crudo -> responde 200
  -> en segundo plano: parsea -> asistencias.attendance_records
```

Corre dentro de la misma API de telemetría (`servidor_api.py`); no es un servicio aparte.

## Código

| Archivo | Qué hace |
|---|---|
| `asistencias/webhook.py` | Ruta `POST /telemetria/webhooks/samsara/asistencias` |
| `asistencias/seguridad.py` | Valida `X-Samsara-Signature` |
| `asistencias/parser.py` | Lee el formulario: operador, tipo, hora, ubicación |
| `asistencias/db.py` | Guarda el evento crudo, el operador y el registro de asistencia |
| `asistencias/sql/001_schema.sql` | Esquema `asistencias` (tablas e índices) |
| `scripts/reprocesar_asistencias.py` | Reprocesa eventos pendientes o con error |

## Comportamiento

- **Sin `X-API-Key`.** Samsara firma cada petición: `X-Samsara-Signature` = `v1=` +
  HMAC-SHA256 del secret del webhook sobre `v1:<X-Samsara-Timestamp>:<cuerpo>`. Si la firma no
  coincide, o el timestamp tiene más de `ASISTENCIAS_TOLERANCIA_FIRMA_SEGUNDOS` (600), responde
  401 y no guarda nada.
- **Responde rápido.** Samsara exige respuesta en menos de 10 s. El evento crudo se guarda en
  `asistencias.webhook_events_raw` y se responde 200; el parseo corre después.
- **Reintentos.** Si no se pudo guardar (BD caída), responde 500 y Samsara reintenta hasta 5 veces
  con backoff. Pasados los reintentos el evento se pierde (ver Riesgos).
- **Idempotente** por `eventId`: un reintento del mismo evento no crea un segundo registro.
- **Ping y otros eventos.** El botón *Test* de Samsara y los eventos que no son `FormSubmitted`
  responden 200 sin guardarse.
- **Otros formularios.** Con `ASISTENCIAS_FORM_TEMPLATE_ID` definido, los envíos de otras
  plantillas quedan en `webhook_events_raw` con estatus `ignorado`.
- **Anomalías, sin bloquear.** `attendance_records.flags` marca `ENTRADA_DUPLICADA`,
  `SALIDA_DUPLICADA` (el registro anterior del operador es del mismo tipo) o
  `SALIDA_SIN_ENTRADA`.
- **Hora.** `occurred_at` es `submittedAtTime` en UTC; `local_date` y `local_time` en
  `ASISTENCIAS_ZONA_HORARIA`. La Driver App puede enviar sin conexión y más tarde, por eso
  `webhook_events_raw.received_at` guarda aparte la hora de recepción.

Estatus de `webhook_events_raw.status`: `pendiente`, `procesado`, `ignorado`, `error`.

| Código | Significado |
|---|---|
| 200 | Recibido (también ping y reintentos ya guardados) |
| 400 | El cuerpo no es JSON o no trae `eventId` |
| 401 | Firma inválida o vencida |
| 500 | No se pudo guardar; Samsara reintenta |

## Configuración (`.env`)

| Variable | Uso |
|---|---|
| `ASISTENCIAS_DB_CONNECTION_STRING` | Cadena ODBC de la base de asistencias. Necesita escritura, por eso no usa las `SQL_*` de TMWSuite (solo lectura). |
| `ASISTENCIAS_WEBHOOK_SECRET` | *Secret key* del webhook, tal como la muestra Samsara (Base64). |
| `ASISTENCIAS_TOLERANCIA_FIRMA_SEGUNDOS` | Antigüedad máxima del timestamp de la firma (600). |
| `ASISTENCIAS_FORM_TEMPLATE_ID` | `formTemplate.id` del formulario de asistencia; vacío acepta todos. |
| `ASISTENCIAS_CAMPO_TIPO_ID` | `fields[].id` del campo Entrada/Salida. Tiene prioridad sobre la etiqueta. |
| `ASISTENCIAS_CAMPO_TIPO_ETIQUETA` | `label` del campo Entrada/Salida (`Tipo de registro`). |
| `ASISTENCIAS_VALORES_ENTRADA` / `ASISTENCIAS_VALORES_SALIDA` | Valores del campo, separados por coma (`Entrada` / `Salida`). |
| `ASISTENCIAS_ZONA_HORARIA` | Zona para la fecha y hora local (`America/Mexico_City`). |

`ASISTENCIAS_FORM_TEMPLATE_ID` y `ASISTENCIAS_CAMPO_TIPO_ID` salen de un payload real: envíe una
prueba del formulario y revise el evento en `webhook_events_raw.payload`.

## Puesta en marcha

1. Crear la base (por ejemplo `Asistencias`) y ejecutar `asistencias/sql/001_schema.sql`. El
   usuario de `ASISTENCIAS_DB_CONNECTION_STRING` necesita `SELECT`, `INSERT` y `UPDATE` en el
   esquema `asistencias`.
2. En el servidor: `git pull`, agregar las variables `ASISTENCIAS_*` al `.env` y reiniciar la tarea
   **API Telemetria**.
3. IIS: copiar `deploy\iis\web.config` a `C:\inetpub\wwwroot\API Telemetria`. El bloque
   `<location path="telemetria/webhooks">` es la única ruta que acepta `POST` y cuerpos de hasta
   1 MB; el resto del sitio sigue solo con `GET` y 1 KB.
4. En Samsara: **Settings > Developer > Webhooks** > crear un webhook con URL
   `https://telemetria.tdr.com.mx/telemetria/webhooks/samsara/asistencias`, suscrito al evento
   de formularios (*Form Submitted*). Copiar su *Secret key* a `ASISTENCIAS_WEBHOOK_SECRET`,
   reiniciar la tarea y usar el botón **Test**: debe responder 200.
5. Enviar el formulario desde la Driver App y revisar:

   ```sql
   SELECT TOP 20 event_id, status, error, received_at FROM asistencias.webhook_events_raw ORDER BY received_at DESC;
   SELECT TOP 20 * FROM asistencias.attendance_records ORDER BY id DESC;
   ```

6. Eventos pendientes o con error (por ejemplo, después de corregir el campo de tipo):

   ```powershell
   python scripts\reprocesar_asistencias.py            # solo pendientes
   python scripts\reprocesar_asistencias.py --errores  # también los que fallaron
   ```

IIS limita cada IP a 60 peticiones por minuto. Samsara envía desde pocas IPs, así que si muchos
operadores envían el formulario a la misma hora algunos eventos pueden recibir 403; Samsara los
reintenta. Si se vuelve frecuente, revise el log de IIS.

## Recomendaciones sobre el formulario

- **Tipo de registro** como lista desplegable obligatoria (Entrada / Salida), sin texto libre.
- Ubicación o geocerca obligatoria, si la plantilla lo permite.
- Que la plantilla no limite los envíos por día (formulario disparado por el operador, no una
  asignación única).
- Que el operador envíe con su cuenta de conductor. `submittedBy` debe ser `driver`; si no, el
  evento queda con estatus `error`.

## Riesgos y pendientes

| Riesgo | Mitigación |
|---|---|
| `FormSubmitted` está en Beta y su esquema puede cambiar | Se guarda el JSON crudo; parser tolerante; reproceso |
| Endpoint caído más tiempo que los 5 reintentos | Pendiente: conciliación diaria con la API de formularios de Samsara |
| El operador olvida marcar salida | Marcas de anomalía y reporte de inconsistencias (pendiente) |
| Datos personales (ubicación de empleados) | Acceso restringido a la base; definir tiempo de retención |

Pendientes del plan original: conciliación con la API de Samsara y reporte diario de horas
trabajadas y de operadores sin registro.

## Operadores

La primera vez que aparece un operador (`submittedBy.id`, el id interno de Samsara), se consulta
`GET /fleet/drivers/{id}` en Samsara (usa `SAMSARA_API_TOKEN`) y se guarda:

- `employee_number`: el usuario del conductor en Samsara, que es el `mpp_id` de TMW.
- `name`: nombre completo de `manpowerprofile` (usa las variables `SQL_*`); si TMW no responde,
  el nombre de Samsara.

Si Samsara no responde, el operador se crea solo con `samsara_driver_id` y el registro de
asistencia se guarda igual. Los operadores ya creados no se vuelven a consultar.
