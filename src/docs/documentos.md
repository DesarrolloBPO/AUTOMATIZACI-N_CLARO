# Carpetas de SharePoint

Sitio: **Claro Hogar Recuperaciones**
Biblioteca: `Documentos compartidos`
Ruta base: `6. BASES DE DATOS / Base Enviada a Operación`

> ⚠️ En RECUPERACIONES la carpeta de WhatsApp está escrita **`Whastapp`** en SharePoint.
> Hay que respetar esa grafía o el enlace no abre. En OUT sí es `Whatsapp`.

## Carpetas por canal

| Canal | RECUPERACIONES | OUT Hogar |
| --- | --- | --- |
| Voice | `Voice Recuperaciones - OCM` | `Voice OUT` |
| SMS | `SMS Recuperaciones` | `SMS OUT` |
| Blaster | `BLASTER Recuperaciones - OCM` | `BLASTER OUT` |
| WhatsApp | `Whastapp Recuperaciones` | `Whatsapp OUT` |

## Estructura real de las carpetas

Las bases no están sueltas en la carpeta del canal: cuelgan de dos niveles más.

```
6. BASES DE DATOS/Base Enviada a Operación/
  RECUPERACIONES/
    SMS Recuperaciones/
      Gestión Agosto-2026/
        12-08-2026/
          Base_Recupero_Sms_12-08-2026.xlsx
```

Recorrer ese árbol carpeta por carpeta serían cientos de llamadas, así que se
usa `search(q='')` sobre la carpeta del canal, que devuelve todos los
descendientes de una sola vez.

## Cómo se conecta el proyecto

**No hay login de usuario.** El registro de Azure es de tipo aplicación: se
autentica con `client_credentials` usando `AZURE_CLIENT_SECRET`, y tiene los
roles de aplicación `Sites.Read.All`, `Sites.Archive.All` y `User.Read.All`.

Por eso hace falta un backend. Ese token da lectura sobre todo SharePoint del
tenant: si estuviera en el navegador, cualquiera lo sacaría desde las
herramientas de desarrollo.

```
navegador  ──/api/...──►  server/index.mjs  ──Graph──►  SharePoint
(sin credenciales)        (aquí vive el secreto)
```

### Piezas

| Archivo | Rol |
| --- | --- |
| `server/folders.mjs` | Las 8 carpetas y sus rutas. Mantener en sync con `src/data/sharepointFolders.ts` |
| `server/graph.mjs` | Token cacheado, reintento ante throttling y llamadas a Graph |
| `server/realbot.mjs` | Cliente del API de RealBot: historial, detalle de un envío y el vigilante que sella la hora del último mensaje |
| `server/inalambria.mjs` | Cliente del API de Inalambria: el historial de SMS, con la misma forma que los envíos de RealBot |
| `server/ocm.mjs` | Cliente del API de OCM: las cargas del marcador y los registros de cada una |
| `server/index.mjs` | API local: `/api/folders`, `/api/files/:id/content`, `/api/realbot/bulk-sends`, `/api/realbot/bulk-sends/:jobId`, `/api/inalambria/sends`, `/api/ocm/loads`, `/api/ocm/loads/:idload/records`, `/api/health` |
| `scripts/dev.mjs` | Levanta API y frontend juntos con `npm run dev` |
| `src/hooks/useSharePoint.ts` | Consume `/api/folders`, sin credenciales |
| `src/services/sendsFromGraph.ts` | Convierte cada archivo en un registro de envío |

### Llamadas a Graph

```
GET /sites/{host}:{sitePath}                              → siteId
GET /sites/{siteId}/drive                                 → driveId
GET /drives/{driveId}/root:/{drivePath}:/search(q='')     → archivos (recursivo)
GET /drives/{driveId}/items/{itemId}/content              → contenido
```

### Cuidados con Graph

- **Throttling**: leer las 8 carpetas en paralelo hace que Graph rechace
  varias con 429. Se leen de a 2 (`MAX_PARALELO`) y se reintenta respetando
  `Retry-After`.
- **Caché**: el resultado se guarda 60 segundos (`API_CACHE_MS`). El botón
  Actualizar pide `?force=1` para saltárselo.

### De archivo a envío

| Columna | De dónde sale |
| --- | --- |
| Canal | Carpeta que contiene el archivo |
| Grupo | Carpeta contenedora (RECUPERACIONES / OUT Hogar) |
| Fecha | Del nombre del archivo (`2026-08-10`, `10_08_2026`, `20260810`); si no se puede leer, de la fecha de modificación |
| Hora | La que reporta la plataforma que envió la base —RealBot en WhatsApp, Inalambria en SMS— si se pudo cruzar (ver más abajo); si no, la del marcado como listo; si tampoco, la de modificación del archivo |
| Campaña | Del nombre del archivo, quitándole fecha, canal y grupo (`src/services/campaign.ts`). Se puede corregir a mano en la tabla |
| Archivo | Enlace directo al archivo en SharePoint |
| Cantidad | Filas del archivo. Se cuenta al marcarlo como listo, que es cuando la app descarga y lee el Excel |

Mientras no haya conexión, la app muestra los datos de ejemplo de `src/data/sends.ts`.

## Seguimiento

El estado de cada envío se guarda en el `localStorage` del navegador
(`src/hooks/useTracking.ts`, clave `seguimiento-mensajes`). Es local a este
equipo: otro usuario no ve lo que se marcó aquí.

Al marcar un envío como listo pasa a la sección **LISTO** y se guardan la hora
del marcado y la cantidad de filas del archivo.

### Hora real de envío

El marcado como listo puede hacerse horas después de que la base salió, así que
la hora real se le pide a la plataforma que la envió:

| Canal | Plataforma | De dónde sale la hora |
| --- | --- | --- |
| WhatsApp | **RealBot** | El último mensaje de la tanda, visto en vivo o reconstruido |
| SMS | **Inalambria** | La del envío, que el API reporta directo |
| Voice, Blaster | — | La del marcado: no salen por ninguna plataforma |

Las dos plataformas devuelven envíos con la misma forma
(`src/services/inalambria.ts` calca la de `realbot.ts`), y por eso el cruce con
los archivos de SharePoint —por lote y por cantidad— es el mismo código para
los dos canales: `matchBulkSends` y `usePlatformSync`. Al final un envío es una
fecha, una hora y una cantidad de destinatarios.

#### RealBot (WhatsApp)

```
GET https://control.realbotia.com/api/channel/bulk-send?limit=&offset=
authorization: <JWT, sin el prefijo Bearer>   ← con "Bearer" responde 401
x-preferred-currency: COP

→ data.rows[]: jobId, status, templateName, channelName,
               total, sent, successCount, errorCount, createdAt (UTC)
   data.pagination: limit, offset, total

GET https://control.realbotia.com/api/channel/bulk-send/<jobId>

→ data: jobId, status, total, sent, successCount, errorCount,
        errorRows[] ← { to, error, raw } por cada mensaje que no salió
```

Es el mismo endpoint que consume el panel en **Mensajería → Envío masivo →
Historial**. Va por el servidor (`server/realbot.mjs`) y no por el navegador:
`control.realbotia.com` no habilita CORS para otros orígenes, y el token no
puede quedar expuesto.

**Cómo se cruza un archivo con su envío.** RealBot no guarda el nombre del
archivo ni el de la campaña, solo la plantilla y el canal. Y **un archivo es un
lote**: las bases grandes se parten y cada lote se sube por separado, así que
el 13/08 hubo 10 archivos `… Lote N.xlsx` y 10 envíos en RealBot.

El amarre se hace primero **por número de lote**, porque los lotes salen en
orden: el lote 4 es el cuarto envío del día. Es lo único que desempata cuando
varios lotes tienen la misma cantidad de filas —ese día hubo ocho de 129—.

Para no marcar mal, el cruce por lote solo se acepta si el día cuadra completo:

- tantos envíos en RealBot como lotes de WhatsApp en SharePoint, y
- el envío de esa posición con los mismos destinatarios que filas tiene el lote.

Si algo no cuadra (una base resubida, dos bases partidas el mismo día) se cae
al cruce **por fecha + cantidad**, que es el de antes:

- Un solo envío coincide → se toma su hora sin preguntar.
- Varios coinciden (pasa: dos bases de 130 el mismo día) → se abre
  `RealbotPicker` para elegir cuál.
- Algún envío del día **va a medias** (80/129) → no se marca nada y se avisa
  que hay que esperar. Con un envío en curso ni la hora ni la cantidad son
  definitivas, y el orden de los lotes todavía no está cerrado.
- Ninguno, o RealBot no responde → queda la hora del marcado y se avisa.

La hora elegida se guarda en el seguimiento como `sentAt`, junto con el `jobId`
para poder rastrearla.

> El número de lote sale del nombre del archivo (`parseBatchFromName`, en
> `src/services/sendsFromGraph.ts`). Un archivo sin `Lote N` en el nombre se
> cruza solo por cantidad.

### La hora del último mensaje

Lo que interesa es la hora en que salió el **último** mensaje de la tanda —un
lote de 129 arranca 11:38 y termina 11:40—, no la del arranque. RealBot no la
publica: de cada envío solo da `createdAt` y el avance `sent`/`total`. Se
revisó el API y las rutas del propio panel: no hay `finishedAt` ni endpoint con
la hora de cada mensaje.

Se resuelve de dos formas, de mejor a peor.

**1. `finished` — mirando el envío en vivo** (`startBulkSendWatcher`, arranca
con el servidor en `server/index.mjs`):

1. Cada `REALBOT_POLL_MS` se revisa el historial en busca de envíos en curso.
2. Al que aparece a medias se le pregunta cada `REALBOT_TRACK_MS` por su
   detalle, hasta que `sent` llega a `total`.
3. Ese instante se guarda en `server/.bulk-send-times.json`, que sobrevive a
   los reinicios y no va al repositorio.

Es exacta al segundo, pero solo existe para lo que pasó con el servidor
prendido.

**2. `export` — reconstruida de las conversaciones**, que es lo que salva los
envíos ya pasados:

```
GET /api/chat/conversations/export?channelId=&dateFrom=&dateTo=&format=excel
→ hoja "Conversaciones", columna «Fecha Envío Plantilla»
```

Esa columna trae la hora en que a cada contacto le salió la plantilla. Cada
envío se queda con los mensajes de **su** plantilla que salieron entre su
arranque y el arranque del siguiente envío **del mismo canal**; el último de
esa ventana es la hora que se busca.

Los dos extremos de la ventana van al minuto: el export no da segundos, así que
un mensaje del envío de las 11:38:33 aparece como 11:38 y, sin redondear el
corte, caería del lado del envío anterior. Por lo mismo la hora sale al minuto,
con los segundos en `00`.

> El export es una fila por conversación, no por mensaje: si a un contacto le
> llegaron dos plantillas ese día solo queda la última. No afecta al máximo de
> cada ventana, pero explica que la cuenta de filas de un envío no dé igual a
> sus destinatarios.

Cada envío sale con `sentAt` (la hora que hay que usar) y `timeSource`:

| `timeSource` | Qué es | Precisión |
| --- | --- | --- |
| `finished` | Último mensaje, visto en vivo | Al segundo |
| `export` | Último mensaje, reconstruido | Al minuto, marcado **al min.** en la tabla |
| `created` | La de arranque | Aproximada, marcada **aprox.** en la tabla |
| `platform` | La que reporta la plataforma | Exacta; es la de los SMS de Inalambria |

La reconstrucción solo se hace cuando se pide una fecha concreta: sin ella
habría que bajar el export de cada canal de cada día del historial. Por eso
`/api/realbot/bulk-sends/:jobId` acepta `?date=`, que es como la pide la app al
marcar. Los exports se guardan en memoria `REALBOT_EXPORT_CACHE_MS`.

### Mensajes que no salieron

Un lote de 129 puede terminar con 128 enviados y 1 con error, y suele ser
**uno solo de los lotes del día**: el 13/08 fue el lote 4, el envío de las
11:38. Al seguimiento va **la cantidad que salió bien**, nunca la del archivo:

- `quantity` ← `successCount` (128), que es lo que se exporta al Excel.
- `errorCount` y `errorRows` ← del detalle del envío: el número y el motivo de
  cada mensaje que falló, p. ej. `573043578437 — (#131000) Something went wrong`.

En la tabla, la celda de cantidad muestra **1 con error** debajo del número, y
el globo trae la lista de los que no salieron.

**Los marcados con versiones anteriores se corrigen solos.** `timeSource` solo
lo escribe la versión que pide el detalle del envío, así que una entrada del
seguimiento sin ese campo viene de antes y se quedó con las filas del archivo
(129) en vez de con los mensajes que salieron (128). `useRealbotSync` las
vuelve a cruzar aunque ya tengan `jobId`, y para eso deja fuera de `usados` los
envíos de los archivos que está revisando: si contaran como usados, cada
archivo se bloquearía a sí mismo y el marcado viejo se quedaría igual.

> ⚠️ El token es el JWT de sesión del panel y **dura unos tres días**. Cuando
> vence, la app avisa y hay que copiarlo de nuevo. Lo correcto sería pedirle a
> RealBot una credencial de servicio.

#### Inalambria (SMS)

Los SMS salen por **Inalambria Express**, y aquí no hace falta ningún rodeo:
la plataforma publica un API propio, con documentación y llaves de servicio.

```
GET https://api.inalambria.express/v1/messages/history
authorization: Bearer sk_live_…
?limit=&offset=&dateFrom=&dateTo=      ← 100 por página como máximo

→ consumptions[]: id, amount, nMessages, sampleMessage,
                  createdAt, isSent, type, scheduledAt, status
   total
```

La llave se crea en **app.inalambria.express → API** y le basta con el permiso
**Leer Historial**. A diferencia de los tokens de RealBot y OCM, no es un JWT de
sesión: no vence a los pocos días y no hay que andar copiándola.

**La hora sale del envío, no del último mensaje.** En WhatsApp una tanda de 129
tarda un par de minutos y por eso hay que perseguir el último mensaje; un SMS
masivo sale de una, así que la hora del envío *es* la hora en que salió. Por eso
estos envíos van con `timeSource: 'platform'` y la tabla no les pone ninguna
advertencia. En los programados la hora buena es `scheduledAt` —cuando de verdad
salió— y no `createdAt`, que es cuando alguien lo dejó listo.

`dateFrom` y `dateTo` van con hora, no con la fecha pelada: si se mandara solo
`2026-08-15` el API tomaría el día en UTC, que en Bogotá se come las cinco
primeras horas y deja entrar las cinco últimas del día anterior.

> El historial del API no separa entregados de fallidos —eso solo se ve en el
> panel—, así que un envío que ya salió cuenta como enviado completo y
> `errorCount` queda en 0. Es la diferencia con RealBot, que sí da `errorRows`.

### Excel de seguimiento

`src/services/trackingExport.ts` parte de la plantilla
`src/docs/seguimientoMensajes.xlsx`:

| Celda | Contenido |
| --- | --- |
| A1:E1 | `Fecha`, `Canal`, `Hora envio`, `Grupo`, `Cantidad enviada` |
| A2 en adelante | Un envío por fila, de los marcados como listos |
| G3:J3 | `WhatsAppRecuperacion`, `SMSRecuperacion`, `WhatsAppOut`, `SMSOut` |
| G4:J4 | Total de cantidad por canal y grupo |

La fecha y la hora se escriben como valores reales de Excel, con los formatos
de la plantilla (`m/d/yy` y `h:mm`), no como texto. El grupo sale como
`Recuperaciones` / `Out`, igual que en la plantilla. Las filas van del envío
más antiguo al más reciente.

Con el botón **Columnas** se elige qué aparece: las cinco de la plantilla vienen
marcadas, y `Campaña` y `Archivo` se pueden añadir. Si se añaden, el bloque de
totales se corre a la derecha para no chocar con ellas.

**El archivo sale idéntico a la plantilla.** No se genera desde cero: se abre
el `.xlsx` con jszip y se le reemplaza solo `xl/worksheets/sheet1.xml`
(`src/services/trackingTemplate.ts`), así que conserva el azul `002060` del
encabezado, la fuente, los bordes y los anchos. La versión libre de SheetJS no
escribe estilos, y por eso no se usa aquí.

> Si cambian los colores o los anchos, basta con reemplazar el `.xlsx` de
> `src/docs/`. Lo que sí vive en código son los títulos de las columnas y la
> fila donde va el bloque de totales.

### Archivos

Sobre cada envío conectado a SharePoint se puede:

- **Descargar** el archivo original tal cual está en la biblioteca.
- **CSV**: convertirlo a CSV UTF-8. Lleva BOM para que no se dañen las tildes
  ni la ñ, y va delimitado por **punto y coma**: es el separador de listas del
  Windows en español, y es lo que hace que Excel abra cada campo en su columna.
  Con comas, Excel mete la fila entera en la columna A.
- **Lotes**: repartir las filas en 2, 3, 4… partes iguales. El encabezado se
  copia en cada lote y todos bajan juntos en un `.zip`. Cada archivo se llama
  como la base más el lote: `Base_Recupero_Whatsapp_14-08-2026 Lote1.csv`.

  Los lotes además **se suben a SharePoint**, a la misma carpeta del día donde
  vive la base original (`… / Gestión Agosto-2026 / 14-08-2026 /`). Al terminar
  se releen las carpetas, así que quedan en la tabla listos para marcar.

  Se suben de a uno: Graph rechaza las peticiones seguidas. Si alguno falla los
  demás siguen, y al final se dice cuáles no quedaron. Si ya existe un archivo
  con ese nombre la subida falla en vez de reemplazarlo: pisar una base que la
  operación ya envió sería peor que el error.

  > ⚠️ **Requiere permiso de escritura.** La aplicación de Azure se autentica
  > como aplicación y de fábrica solo tiene `Sites.Read.All`. Sin escritura
  > sobre el sitio (`Sites.Selected` con rol `write`, concedido por un
  > administrador de Entra ID) el zip baja igual, pero la subida responde 403 y
  > la app lo avisa en pantalla.

## Tipificaciones: las cargas de OCM

**OCM** es el marcador de la operación. Cada base que se le sube queda ahí como
una **carga**, y sus registros salen ya gestionados: con la tipificación con la
que el asesor cerró cada uno. Es exactamente lo que compara Tipificaciones, así
que ahora se leen directo en vez de bajarlos del panel de OCM para volverlos a
subir aquí.

En la pantalla hay dos pestañas: **Cargas de OCM** y **Mi equipo**. Se pueden
mezclar —una carga y un Excel del equipo cuentan como un solo conjunto de
registros, igual que dos lotes de la misma base—, y cada archivo de la lista
lleva de dónde salió.

### El protocolo, que no es el de siempre

Todo el API de OCM va por un único POST, y con tres rarezas:

```
POST https://winbpoglobal.ocmsoft.net:8462/OCMAPI/DEV/Select
authorization: Bearer <JWT de sesión>
content-type: text/plain
cuerpo: gzip de {"data": [consulta, …parámetros]}

→ gzip de un JSON
```

1. **El cuerpo va comprimido**, con `Content-Type: text/plain`. La respuesta
   viene igual: gzip de un JSON.
2. **La consulta es opaca.** `data[0]` no es SQL ni el nombre de un método: es
   una cadena cifrada que el servidor de OCM sabe traducir a la consulta que
   toca. El panel las trae dentro de su propio código, así que en
   `server/ocm.mjs` van **copiadas tal cual**. No se pueden inventar ni
   modificar; si OCM cambia su panel habría que volver a copiarlas.
3. **El resto de `data` son los parámetros**, en orden.

El AES que se ve en el panel es solo para guardar cosas en el `localStorage` del
navegador. El API no lo usa.

### ⚠️ Las cabeceras van con mayúsculas, y no es un detalle

El servidor de OCM busca las cabeceras **respetando mayúsculas**: quiere
`Authorization` y `Content-Type` tal cual. Con `authorization` en minúscula hace
como si la petición viniera sin credencial y responde:

```
401 {"result":"error","description":"No valid key"}
```

El estándar HTTP dice que los nombres de cabecera **no** distinguen mayúsculas,
así que `fetch` las pasa todas a minúscula y no hay forma de evitarlo. Por eso
`server/ocm.mjs` usa `node:https` y no `fetch`: manda los nombres tal como se
escriban. Chrome y `curl` funcionan por lo mismo, las mandan capitalizadas.

Dos cosas más que costaron encontrarse:

- **`«No valid key»` no significa lo que parece.** Es el 401 genérico: sale
  igual con un token vencido, con uno bueno mal enviado, o sin ninguna
  credencial. No dice nada del campo `key` del token.
- **Una conexión nueva por petición** (`agent: false`). Node reutiliza la
  anterior por defecto y este servidor la corta a la segunda —«socket hang
  up»—, que es justo lo que pasa al paginar una carga grande.

Con el panel (`login.php`, `auth.php`) nada de esto aplica: eso es PHP y no le
importa ni la caja de las cabeceras ni la reutilización de conexiones.

Las dos consultas que se usan:

| Qué trae | Parámetros |
| --- | --- |
| Las cargas | `[usuario]` |
| Los registros de una carga | `[skilldef, idload, cuántos, desde]` |

Los registros se piden de a 1000, que es como pagina el propio panel: una carga
no viene entera de una sola vez.

> Antes de leer la respuesta hay que quitarle los caracteres de control. Los
> datos de la operación los traen —saltos de línea dentro de las notas del
> asesor— y sin eso el `JSON.parse` se cae. El panel de OCM hace lo mismo.

### De carga a hoja

Los registros llegan como una lista de objetos y el servidor los deja como
encabezados y filas, para que Tipificaciones no distinga entre una carga y un
Excel arrastrado desde el equipo: las dos cosas terminan siendo un `SheetData`.

Las columnas salen de recorrer **todos** los registros y no solo el primero: OCM
omite las que van en `null`, así que un registro puede traer menos que otro.

Traen las columnas de la base y las que pone el marcador. Las que importan:

| Columna | Qué es |
| --- | --- |
| `endresultdesc` | La tipificación con la que quedó cerrado el registro |
| `CVAON`, `SUSCRIPTOR`, `number1` | Las que la pantalla ya buscaba para contar |
| `lastagent`, `attempt`, `datelastcall` | Quién lo gestionó, cuántos intentos y cuándo |

### Cómo se autentica

OCM **no ofrece llaves de servicio**. Lo único que entiende su API es el JWT de
sesión del panel, y ese token es peor que el de RealBot en dos sentidos: dura
unas cinco horas en vez de tres días, y **se invalida cada vez que la sesión del
panel se renueva**. Un token recién copiado puede morir en minutos: el API
responde `{"result":"error","description":"No valid key"}` con el `exp` todavía
a horas de distancia.

Por eso el servidor no usa un token copiado, sino un **usuario y una contraseña
del panel** (`OCM_USER` / `OCM_PASSWORD`), y se saca sus propios tokens:

```
POST /ocmadmin/login.php   (user, password)   → cookie de sesión
GET  /ocmadmin/auth.php    (con esa cookie)   → { bearer_token }
```

El token se guarda en memoria y se vuelve a pedir un minuto antes de que venza.
Si aun así el API contesta 401, el servidor entra de nuevo y reintenta una vez:
ese es justo el caso que esto viene a resolver.

La primera visita a `login.php` no es de adorno: PHP abre ahí la sesión y manda
su cookie, y el envío del formulario es lo que la marca como autenticada. Sin
esa visita el POST llegaría sin sesión que autenticar.

> ⚠️ Conviene un usuario de OCM **dedicado a la aplicación**, no el de una
> persona. Si comparten usuario, cada vez que uno entra puede dejar al otro sin
> sesión, y el servidor y quien esté en el panel se van a estar tumbando.

`OCM_TOKEN` sigue existiendo como salida de emergencia para no guardar
credenciales, pero hay que estar copiándolo a mano.

## Cómo se corre

```
npm install
npm run dev
```

`npm run dev` levanta las dos cosas: la API en el puerto 3001 y el frontend en
el 5173, que le hace proxy a `/api`. Para correrlas por separado están
`npm run dev:api` y `npm run dev:web`.

## Configuración

En `.env` (que **no** se sube al repo):

| Variable | Para qué |
| --- | --- |
| `AZURE_TENANT_ID` | Tenant de Entra |
| `AZURE_CLIENT_ID` | Registro de la aplicación |
| `AZURE_CLIENT_SECRET` | Secreto del registro. **Solo lo lee el servidor** |
| `API_PORT` | Puerto de la API, 3001 por defecto |
| `API_CACHE_MS` | Cuánto se cachea la lectura de carpetas, 60000 por defecto |
| `REALBOT_TOKEN` | JWT de sesión de RealBot. **Solo lo lee el servidor**. Sin él la app funciona, pero sin hora real de WhatsApp |
| `REALBOT_API_URL` | Base del API de RealBot, `https://control.realbotia.com/api` por defecto |
| `REALBOT_TIMEZONE` | Zona con la que se convierten las horas, `America/Bogota` por defecto |
| `REALBOT_POLL_MS` | Cada cuánto se busca un envío en curso, 15000 por defecto |
| `REALBOT_TRACK_MS` | Cada cuánto se mira un envío ya en curso, 2000 por defecto. Bajarlo da una hora de fin más exacta a cambio de más consultas |
| `REALBOT_STATE_FILE` | Dónde se guardan las horas de fin, `server/.bulk-send-times.json` por defecto |
| `REALBOT_EXPORT_CACHE_MS` | Cuánto se guarda un export de conversaciones ya bajado, 600000 por defecto |
| `OCM_USER`, `OCM_PASSWORD` | Usuario del panel de OCM con el que el servidor entra solo a sacar sus tokens. **Solo los lee el servidor**. Sin ellos Tipificaciones sigue aceptando archivos del equipo, pero no muestra las cargas |
| `OCM_API_URL` | Base del API de OCM, `https://winbpoglobal.ocmsoft.net:8462` por defecto |
| `OCM_PANEL_URL` | Base del panel, de donde salen los tokens, `https://winbpoglobal.ocmsoft.net/ocmadmin` por defecto |
| `OCM_TOKEN` | Salida de emergencia: el JWT copiado a mano del panel. Solo se usa si no hay `OCM_USER` ni `OCM_PASSWORD`, y hay que estar copiándolo |
| `INALAMBRIA_TOKEN` | Llave del API de Inalambria (`sk_live_…`), con permiso «Leer Historial». **Solo la lee el servidor**. Sin ella los SMS quedan con la hora del marcado |
| `INALAMBRIA_API_URL` | Base del API de Inalambria, `https://api.inalambria.express/v1` por defecto |
| `INALAMBRIA_TIMEZONE` | Zona con la que se convierten las horas, `America/Bogota` por defecto |

El registro necesita permisos de **aplicación** (no delegados) de Microsoft
Graph con consentimiento de administrador. Los que ya tiene son
`Sites.Read.All`, `Sites.Archive.All` y `User.Read.All`.

Para **subir los lotes** hace falta además escritura. Lo pendiente, que tiene
que hacer un administrador de Entra ID:

1. Agregarle a la aplicación el permiso `Sites.Selected` y dar el
   consentimiento de administrador.
2. Concederle el rol `write` sobre el sitio `ClaroRecuperaciones`. Se hace con
   una llamada a Graph, no desde el portal:

   ```
   POST /sites/{siteId}/permissions
   {
     "roles": ["write"],
     "grantedToIdentities": [
       { "application": { "id": "<AZURE_CLIENT_ID>", "displayName": "<nombre>" } }
     ]
   }
   ```

`Sites.Selected` acota la escritura a ese único sitio; `Sites.ReadWrite.All`
también funcionaría, pero le daría a la app escritura sobre todo el tenant.

> ⚠️ La app lee SharePoint con los permisos de la aplicación, no con los del
> usuario que la abre. Cualquiera que alcance el servidor ve todo lo que la
> aplicación puede leer. Mientras corra en local no hay problema; si se publica,
> hay que ponerle autenticación de usuario por delante.


Enlaces: 

OUT: 

https://bpoglobalservices.sharepoint.com/sites/ClaroRecuperaciones/Documentos%20compartidos/Forms/AllItems.aspx?id=%2Fsites%2FClaroRecuperaciones%2FDocumentos%20compartidos%2F6%2E%20BASES%20DE%20DATOS%2FBase%20Enviada%20a%20Operaci%C3%B3n%2FOUT%20Hogar&viewid=71a300db%2D69b3%2D4d0b%2D8354%2Ded99bb1a587f


RECUPERACIONES:

https://bpoglobalservices.sharepoint.com/sites/ClaroRecuperaciones/Documentos%20compartidos/Forms/AllItems.aspx?id=%2Fsites%2FClaroRecuperaciones%2FDocumentos%20compartidos%2F6%2E%20BASES%20DE%20DATOS%2FBase%20Enviada%20a%20Operaci%C3%B3n%2FOUT%20Hogar&viewid=71a300db%2D69b3%2D4d0b%2D8354%2Ded99bb1a587f



RealBot:

https://app.realbotia.com/dashboard/default


OCM:
https://winbpoglobal.ocmsoft.net/ocmadmin


SMS:
https://app.inalambria.express/co