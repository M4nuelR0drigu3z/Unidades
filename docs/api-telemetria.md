# API de estatus de unidades

`api_telemetria.py` expone como JSON el estatus de las unidades de cada centro operativo
(etiquetas `EC-xx` de Samsara). `servidor_api.py` la arranca en el servidor.

## Endpoint

```
GET /telemetria/consultarEstatus?centro_operativo=EC-05
X-API-Key: <TELEMETRIA_API_KEY>
```

`centro_operativo` acepta:

- Un centro: `EC-05`. Responde un objeto.
- Varios separados por coma: `EC-05,EC-10` (máximo 10). Responde una lista, un objeto por centro.
- `TODOS`: todos los centros `EC-xx` que existen en Samsara. Responde una lista.

### Qué centros existen y con qué reglas

La API descubre los centros desde las etiquetas de Samsara con nombre `EC-` y dos dígitos (se
vuelven a leer cada 30 minutos), así que un centro nuevo en Samsara queda disponible sin cambiar
código. Cualquier otro nombre responde 404 sin consultar Samsara.

| Centro | Reglas |
|---|---|
| Con reporte propio que cruza Logitrack en `config/reportes.json` (hoy EC-05) | Las de ese reporte: Samsara + Logitrack, sus geocercas y umbrales. |
| Todos los demás | Generales: solo Samsara y su historial; excluye las geocercas con la etiqueta del centro (como EC-05), las geocercas especiales de `filtros_base` (bases TDR, CEDIS) y las detenidas a 400 m de ellas; velocidad de 3 mph o menos pasa a historial para confirmar la detención. |

Los reportes que solo generan Excel (`Reporte Sayer`, `Reporte EC-02`) no se usan en la API.

Respuesta de un centro:

```json
{
  "centro_operativo": "EC-05",
  "fecha": "2026-10-05",
  "hora": "11:30:07",
  "total_unidades": 35,
  "resumen": {"detenido": 14, "ruta": 21, "bloqueado": 1},
  "unidades": [
    {
      "unidad": "1939",
      "estatus": "DETENIDO",
      "tiempo_minutos": 1435,
      "coordenadas": {"latitud": 19.631638, "longitud": -99.17491},
      "ubicacion": "Avenida Independencia, Tultitlán, MEX, 54915",
      "fecha_gps": "2026-10-05 11:29:41",
      "operador": {"id_operador": "LOZABN", "nombre": "ABNER URIEL LOZANO ALMAZAN", "telefono": "5512345676"},
      "bloqueo": {"estado": "BLOQUEADA", "fecha": "2026-10-05 11:28:12"}
    }
  ]
}
```

- `fecha` y `hora` son el momento del cálculo (hora de México).
- `estatus` es solo `DETENIDO` o `RUTA`. Internamente, `REVISAR` y `RETEN` se entregan como
  `DETENIDO` y `TRAFICO LENTO` como `RUTA`; el detalle sigue en el Excel y el chat del reporte.
  Las unidades vienen ordenadas con las detenidas primero.
- `tiempo_minutos` es el tiempo detenido; `null` en `RUTA` o si aún no se pudo calcular.
  Se busca en el historial GPS de Samsara (ventanas de 1, 3, 6, 12 y 24 h) el último punto en
  movimiento o lejos de la posición actual. Si en 24 h no hay ninguno, vale `1440`
  (detenida al menos 24 h).
- `fecha_gps` es la hora de la lectura de donde salen las coordenadas (Samsara, o Logitrack si
  la unidad se rescató con Logitrack). Una unidad apagada deja de reportar, así que en las
  detenidas puede tener varios minutos o más: la posición sigue siendo la última conocida.
- `operador` es el conductor (no pasajero) más reciente que Samsara asignó a la unidad en las
  últimas 24 h; `null` si no hubo asignación. Su usuario en Samsara es el `mpp_id` de
  `manpowerprofile` en TMW, de donde salen el nombre completo y el `telefono`
  (`mpp_currentphone`, solo dígitos; algunos tienen 8 dígitos, sin lada). Si el usuario no existe
  en TMW, o TMW no responde, `nombre` es el usuario de Samsara y `telefono` es `null`. El
  catálogo de operadores se lee cada `TELEMETRIA_CACHE_UNIDADES_SEGUNDOS` (600).
- `bloqueo` es el paro de motor según el campo `unit_lock` de Logitrack:
  - `estado`: `BLOQUEADA` (`unit_lock` 1), `DESBLOQUEADA` (0) o `SIN DATO` (Logitrack no lo
    reporta o la unidad no está en Logitrack).
  - `fecha`: hora de la lectura de Logitrack de donde sale el estado; `null` si la unidad no está
    en Logitrack. El estado es el de la última lectura aunque sea vieja: revise la fecha antes
    de confiar en él.
  - `resumen.bloqueado` cuenta las unidades con estado `BLOQUEADA`.
  - Sale en todos los centros. En los que no cruzan con Logitrack (todos menos EC-05) solo se
    toma el bloqueo; el estatus sigue igual. Logitrack se consulta una vez para toda la flota
    cada `TELEMETRIA_CACHE_LOGITRACK_SEGUNDOS` (120). Si Logitrack no responde, todas quedan en
    `SIN DATO` y el estatus sale igual.
- Las unidades omitidas por patio, geocerca o GPS viejo no aparecen, igual que en el reporte.

| Código | Significado |
|---|---|
| 200 | Consulta correcta |
| 401 | Falta `X-API-Key` o no coincide |
| 429 | IP bloqueada temporalmente por claves inválidas |
| 404 | Algún centro operativo no existe en Samsara |
| 422 | Más de 10 centros en una consulta |
| 502 | Samsara no respondió (Logitrack caído no es error: se usa solo Samsara) |
| 503 | El servidor no tiene claves configuradas |

## Catálogo de unidades

```
GET /telemetria/consultarUnidades?division=EC-05
X-API-Key: <TELEMETRIA_API_KEY>
```

Unidades de TMWSuite (`tractorprofile`) con su división, flota y placas. La flota se toma de
`trc_fleet`, y su nombre, de `VW_Fleet_Division` (o de `labelfile` con `labeldefinition='Fleet'`).
Todos los filtros son opcionales y se combinan:

| Parámetro | Ejemplo | Filtra |
|---|---|---|
| `unidad` | `1939,1786` | Una o varias unidades |
| `division` | `EC-05,EC-10` | Una o varias divisiones |
| `flota` | `40` | ID de flota |
| `incluir_bajas` | `true` | Incluye las unidades dadas de baja (por defecto se omiten) |

`activa` no depende de `trc_status`. Una unidad es baja si su flota (`trc_fleet`) es la 17, que en
`labelfile` (`labeldefinition='Fleet'`) es `Out`, o si su división es `UNK` o está vacía. Una unidad con
`trc_status = 'OUT'` asignada a una flota/proyecto y con división sigue activa; una con
`trc_status = 'AVL'` en la flota 17 no lo está.

```json
{
  "total_unidades": 97,
  "unidades": [
    {"unidad": "1939", "division": "EC-05", "flota": {"id": 40, "nombre": "MeLi Dedicado SD05"},
     "placas": "58BA9Y", "activa": true}
  ]
}
```

El catálogo completo se lee de SQL con una sola consulta fija y se guarda
`TELEMETRIA_CACHE_UNIDADES_SEGUNDOS` (600); los filtros se aplican en memoria, así que ningún valor
del cliente llega al SQL. Usa las variables `SQL_*` del `.env`. Se recomienda que `SQL_USER` sea un
usuario de solo lectura. Si SQL no responde, el endpoint responde 502 sin detalles.

`GET /salud` responde sin clave, con los segundos desde el último cálculo de cada centro. La
documentación interactiva (`/docs`) está apagada salvo con `TELEMETRIA_DOCS=true`.

## Rendimiento

Calcular un centro tarda ~5–20 s (Samsara, Logitrack e historial GPS). Por eso la API recalcula
en segundo plano los centros de `TELEMETRIA_CENTROS` (`TODOS` por defecto), de
`TELEMETRIA_HILOS_REFRESCO` (4) en paralelo: los 8 centros tardan ~35 s. Las consultas responden
al instante con el último cálculo; una consulta de un centro que se está calculando en ese momento
espera el resultado nuevo.

Los ciclos están alineados al reloj: empiezan en múltiplos de `TELEMETRIA_REFRESCO_SEGUNDOS` (180),
es decir 12:00:00, 12:03:00 … 12:30:00, así que siempre hay un corte a las :00 y a las :30. Para
tener el corte de la hora o la media hora de todos los centros, consulte a partir de las :01 y :31.
El intervalo debe dividir 30 minutos (60, 120, 180, 300, 600…); si no, el log lo advierte al
arrancar. El primer cálculo se hace al arrancar el servidor, sin esperar la marca.

Si el refresco falla (por ejemplo, Samsara no responde) y el último cálculo tiene más de
`TELEMETRIA_CACHE_SEGUNDOS` (300), la siguiente consulta recalcula en ese momento; si tampoco puede,
responde 502. Nunca se sirve un estatus más viejo que ese límite.

## Configuración

En `.env`:

```
TELEMETRIA_API_KEYS=erp:<clave1>,portal:<clave2>
TELEMETRIA_HOST=127.0.0.1
TELEMETRIA_PUERTO=8010
TELEMETRIA_CENTROS=TODOS
TELEMETRIA_REFRESCO_SEGUNDOS=180
TELEMETRIA_CACHE_SEGUNDOS=300
```

- `TELEMETRIA_API_KEYS`: una clave por consumidor (`nombre:clave`, separados por coma). Para
  revocar a un consumidor se borra su par y se reinicia la tarea. El log registra qué consumidor
  hizo cada consulta. `TELEMETRIA_API_KEY` (una sola clave) sigue funcionando como consumidor
  `general`.
- `TELEMETRIA_HOST=127.0.0.1`: la API solo escucha dentro del servidor; el acceso externo entra por
  IIS con HTTPS.
- Opcionales: `TELEMETRIA_DOCS=true` enciende `/docs` (apagado por defecto);
  `TELEMETRIA_MAX_INTENTOS_FALLIDOS` (10), `TELEMETRIA_VENTANA_FALLOS_SEGUNDOS` (600) y
  `TELEMETRIA_BLOQUEO_SEGUNDOS` (900) controlan el bloqueo por claves inválidas;
  `TELEMETRIA_MAX_CONEXIONES` (50); `TELEMETRIA_HILOS_REFRESCO` (4) centros calculados a la vez.

Genere cada clave con:

```powershell
.\.venv\Scripts\python.exe -c "import secrets; print(secrets.token_urlsafe(32))"
```

## Seguridad

| Capa | Protección |
|---|---|
| IIS | HTTPS con el certificado del servidor, HSTS, solo `GET`, solo se publica `/telemetria/*`, límite de 60 peticiones/minuto y 10 simultáneas por IP, sin encabezado `Server` |
| Firewall | El puerto 8010 no se abre; solo IIS (443) es accesible desde fuera |
| API | Clave por consumidor; 10 claves inválidas en 10 min bloquean la IP 15 min (429); `/docs` apagado; respuestas `Cache-Control: no-store`; errores sin detalles internos; solo lectura |
| Servidor | Ejecutar la tarea con una cuenta sin privilegios de administrador y restringir el `.env` a esa cuenta |

## Ejecutar en local

```powershell
$env:TELEMETRIA_DOCS = "true"
.\.venv\Scripts\python.exe .\servidor_api.py
```

Consulte `http://127.0.0.1:8010/docs` (botón **Authorize** con la clave) o:

```powershell
Invoke-RestMethod "http://127.0.0.1:8010/telemetria/consultarEstatus?centro_operativo=EC-05" `
  -Headers @{"X-API-Key"="<clave>"} | ConvertTo-Json -Depth 5
```

## Producción en el servidor

### 1. Código y tarea programada

1. Actualizar código y dependencias:

   ```powershell
   cd C:\Users\Administrator\source\repos\Unidades-1
   git pull
   & "C:\Users\Administrator\AppData\Local\Programs\Python\Python313\python.exe" -m pip install -r requirements.txt
   ```

2. Agregar al `.env` del servidor las variables `TELEMETRIA_*` de arriba.
3. Crear la tarea **API Telemetria**:
   - Desencadenador: **Al iniciar el sistema**.
   - Acción: programa
     `C:\Users\Administrator\AppData\Local\Programs\Python\Python313\pythonw.exe`, argumentos
     `servidor_api.py`, iniciar en `C:\Users\Administrator\source\repos\Unidades-1`.
   - General: **Ejecutar tanto si el usuario inició sesión como si no**.
   - Configuración: desmarcar **Detener la tarea si se ejecuta durante más de…**; **Si la tarea
     no se puede ejecutar, reiniciar cada 1 minuto**, hasta 3 veces; **No iniciar una instancia
     nueva** si ya se está ejecutando.

### 2. IIS con HTTPS

1. Instalar en el servidor (una sola vez):
   - **URL Rewrite** y **Application Request Routing (ARR)** de Microsoft.
   - El rol **Servidor web > Seguridad > Restricciones de IP y dominio** (Administrador del
     servidor > Agregar roles y características).
2. En el Administrador de IIS, seleccionar el **servidor** > **Application Request Routing Cache**
   > **Server Proxy Settings** > marcar **Enable proxy** y dejar **Preserve client IP in the
   following header: X-Forwarded-For** > Aplicar.
3. Publicar la API, en una de dos formas:
   - **Sitio propio (recomendado):** crear la carpeta `C:\inetpub\wwwroot\API Telemetria`, copiar
     `deploy\iis\web.config` ahí y crear un sitio con esa carpeta y un enlace **https** con el
     certificado existente (puerto 443 con un nombre de host propio si el certificado lo cubre, o
     un puerto como 8443).
   - **Dentro de un sitio HTTPS existente:** copiar las reglas de `deploy\iis\web.config` al
     `web.config` de ese sitio (solo los bloques `rewrite` y `security`). La API queda en
     `https://<sitio>/telemetria/consultarEstatus`.
4. Probar desde otro equipo:

   ```powershell
   Invoke-RestMethod "https://<host>/telemetria/consultarEstatus?centro_operativo=EC-05" `
     -Headers @{"X-API-Key"="<clave>"} | ConvertTo-Json -Depth 5
   ```

5. Documentación para clientes: copiar la carpeta `deploy\iis\documentacion` a la carpeta del
   sitio (`C:\inetpub\wwwroot\API Telemetria\documentacion`). Queda en `https://<host>/documentacion/`, y
   la raíz del sitio redirige ahí. Es pública y no contiene claves.
6. Si existía la regla de firewall del puerto 8010, eliminarla:

   ```powershell
   Remove-NetFirewallRule -DisplayName "API Telemetria"
   ```

El log queda en `api_telemetria.log` (rota a 5 MB y conserva 5 archivos). Después de un
`git pull`, reinicie la tarea para cargar el código nuevo. IIS sirve una copia de la
documentación, no la del repo: si cambió `deploy\iis\documentacion`, vuelva a copiarla:

```powershell
Copy-Item "C:\Users\Administrator\source\repos\Unidades-1\deploy\iis\documentacion\*" `
  "C:\inetpub\wwwroot\API Telemetria\documentacion\" -Recurse -Force
```
 Revise en el log los avisos
`Clave invalida desde` y `bloqueada`: muchas apariciones indican que alguien está probando claves.
