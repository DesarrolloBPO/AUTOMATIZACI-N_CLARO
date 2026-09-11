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

Aparte de las ocho de canal hay **dos carpetas sueltas**, que no son envíos
sino las bases de las que RPA Excel toma lo que reparte entre los robots:

```
6. BASES DE DATOS/Base Plana/                 → /api/base-plana
6. BASES DE DATOS/Consolidado/Activos OT/     → /api/activos-ot
```

Van por su cuenta y no por `/api/folders` a propósito: si entraran por ahí,
aparecerían en las tablas de envíos del panel. En la interfaz salen como las
dos primeras pestañas de RPA Excel, como dos carpetas más de las vigiladas en
Novedades y en el menú «Abrir en SharePoint».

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
| `server/buzon.mjs` | El buzón de los robots: las carpetas de cada RPA, el reparto a `entrada` y la lectura de `salida` |
| `server/index.mjs` | API local: `/api/folders`, `/api/files/:id/content`, `/api/realbot/bulk-sends`, `/api/realbot/bulk-sends/:jobId`, `/api/inalambria/sends`, `/api/ocm/loads`, `/api/ocm/loads/:idload/records`, `/api/base-plana`, `/api/activos-ot`, `/api/buzon`, `/api/buzon/:rpa/entrada`, `/api/buzon/:rpa/:carpeta/:archivo/content`, `/api/health` |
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
- **Caché**: el resultado se guarda 10 segundos (`API_CACHE_MS`). El botón
  Actualizar pide `?force=1` para saltárselo. La caché es del servidor, así que
  diez pestañas abiertas siguen siendo una sola lectura de Graph.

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

## Cómo se pone al día la pantalla

Todos los módulos se mantienen solos: **cada 15 segundos** (`VITE_REFRESH_MS`,
en `useAutoRefresh`) y también al volver a la pestaña, que es cuando alguien
quiere ver lo de ahora. En segundo plano no sondean: no tiene sentido leer para
nadie. Y la lectura de fondo no anuncia que está leyendo —solo la primera y el
botón «Actualizar» lo hacen—, para que la pantalla no parpadee cada quince
segundos.

| Módulo | Qué relee |
| --- | --- |
| Dashboard | Las 8 carpetas de SharePoint, y con ellas el cruce contra RealBot e Inalambria |
| Wasapi | Los chats del día y su dato. Solo si el día que se mira es **hoy**: los pasados ya no cambian |
| Tipificaciones | Las cargas de OCM |
| RPA Excel | Las dos carpetas de bases —Base Plana y Activos OT— y el buzón de los robots |

### La API responde ya y se pone al día por detrás

Sondear rápido no puede significar esperar en cada sondeo: leer un día de
Wasapi cuesta unos **doce segundos** —el tablero del embudo, `/v3/…/stages`, se
lleva catorce él solo— y si cada vuelta esperara la lectura, la pantalla viviría
cargando.

Por eso `servirConCache()` en `server/index.mjs` responde con lo último que
sabe y, si ya pasó de `API_CACHE_MS`, **dispara la relectura sin hacer esperar a
nadie**: el sondeo siguiente recibe lo nuevo. La respuesta lo dice en `stale`.

De una misma clave se lee **una sola vez a la vez**: diez pestañas abiertas, o
el sondeo pisándose con «Actualizar», comparten esa lectura en lugar de
disparar diez contra Graph o contra Wasapi.

Las claves son `folders`, `base-plana`, `activos-ot`, `ocm-loads` y `wasapi:<fecha>`. Subir un
archivo invalida `folders`, `base-plana` y `activos-ot` a mano, para que el
lote aparezca de una y no cuando toque el sondeo. El buzón no se cachea.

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

### El protocolo, que tiene dos caras

Todo cuelga de `/OCMAPI/DEV`, pero se pide de dos maneras distintas.

**Las listas del panel** son REST de toda la vida, y así se leen las cargas:

```
GET https://winbpoglobal.ocmsoft.net:8462/OCMAPI/DEV/conn/data/loads?skip=0&take=100000
Authorization: Bearer <JWT de sesión>

→ { "data": [ … ], "totalCount": 0 }
```

Sin `take` devuelve solo las primeras cien. `totalCount` llega en cero: no se
puede usar para paginar, por eso se piden todas de una (hoy son unas 819).

**Lo demás** va por POST a una ruta con nombre, con el cuerpo comprimido. Así
se leen los registros de una carga:

```
POST https://winbpoglobal.ocmsoft.net:8462/OCMAPI/DEV/Loads/GetDataByLoad
Authorization: Bearer <JWT de sesión>
Content-Type: text/plain
cuerpo: gzip de {"skilldef": …, "idload": …, "limit": 1000, "offset": 0}

→ gzip de un JSON
```

El AES que se ve en el panel es solo para guardar cosas en el `localStorage` del
navegador. El API no lo usa.

> **Agosto de 2026: el panel cambió y se llevó el protocolo viejo.** Antes todo
> era un único `POST /OCMAPI/DEV/Select` cuyo `data[0]` era una consulta
> cifrada, copiada del código del panel. Ese endpoint ya no existe —responde
> `404 - File Does Not Exists`— y con él se fueron las consultas copiadas. Si el
> panel vuelve a cambiar, las rutas nuevas salen igual que salieron estas: del
> bundle de `/ocmadmin/assets`, donde cada pantalla dice a qué ruta le pega.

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

Esto vale para los POST comprimidos. Las listas REST (`/conn/…`) no son tan
tiquismiquis: aceptan la cabecera en minúscula, así que esas sí se piden con
`fetch`, que además ahorra descomprimir a mano.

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

## Wasapi: el dato de cada chat

De los SMS y los WhatsApp que salen sale gente que contesta, y esa gente la
atiende la operación en **Wasapi**. La pregunta de siempre —cuántos quedaron
interesados hoy, cuántos fueron venta— se respondía entrando chat por chat al
panel. El módulo «Wasapi» la responde de una: los chats del día, cada uno con
su dato, filtrables y con descarga a Excel.

### Qué es el «dato»

La etapa del **embudo**. Wasapi tiene un tablero tipo kanban por línea de
WhatsApp —en esta cuenta, «Embudo claro»— con una columna por etapa:

```
Contacto · Efectivo · util · Interesado · Venta Cantada · Cierre perdido
```

Cuando el asesor arrastra el chat a una columna, esa etapa es la que aparece en
el panel encima del nombre del contacto. El chat que nadie movió no está en el
embudo: ese es el que aquí sale **En blanco**.

No es lo mismo que las **etiquetas**, que son otra cosa y conviven con esto
(Cliente, Comercial, Seguimiento, Venta potencial…). Las etiquetas también
llegan y se ven debajo del nombre, pero el filtro es por etapa.

### Las dos líneas

La cuenta tiene **dos números** de WhatsApp y cada uno es una campaña: **OUT** y
**Recuperaciones**, las mismas de las carpetas de SharePoint. Cada conversación
dice por cuál entró en `from_id`, que es el id de la línea, así que se lee la
lista de líneas para ponerles nombre:

```
GET /v1/whatsapp-numbers
    → id, display_name, phone_number de cada línea
```

Los nombres los pone `WASAPI_LINES`, emparejando por número:

```
WASAPI_LINES=OUT:573138424338,RECU:573102510887
```

Hace falta porque en Wasapi las dos se llaman igual —«Global Net Solutions»— y
por el nombre no se distinguen. Con eso, la pantalla filtra por campaña y la
columna «Campaña» dice de cuál es cada chat.

El filtro ofrece **las dos líneas siempre**, aunque ese día solo hayan entrado
chats por una: el número se escoge antes de saber qué trajo el día, y la que no
trajo nada sale con su cero, apagada. Antes se armaba con las líneas que
tuvieran chats y en un día de una sola campaña el filtro desaparecía.

El **embudo**, en cambio, es uno solo para las dos campañas: hoy existe «Embudo
claro», que cuelga de una de las dos líneas, pero se le mueven contactos de las
dos. Está comprobado con los chats de un día: hay leads de la línea que no es la
suya. O sea que el dato no depende de por cuál número entró el chat, sino de si
alguien lo movió en el tablero.

Si algún día se quisieran embudos separados por campaña, habría que crearlos en
Wasapi y leer los dos aquí: `getFunnel()` hoy escoge uno.

### De dónde sale

Del API pública de Wasapi, `https://api-ws.wasapi.io/api`, con el token en
`Authorization: Bearer`:

```
GET /v1/conversations?dates=YYYY-MM-DD,YYYY-MM-DD&per_page=50&all_agents=true
    → los chats del día: contacto, último mensaje, estado, agente, etiquetas.
      Pagina por cursor (`pagination.next_cursor`, `has_more`).

GET /v1/funnels
    → los embudos con sus etapas, para saber cuáles son y en qué orden van.
```

### El día no es el de Wasapi

Ese `dates` es un rango de **días de UTC**, y las horas de los chats también
vienen en UTC. El día de la operación no es ese: el 20/08 de Bogotá empieza el
20 a las 05:00 UTC y termina el 21 a las 04:59. Pedirle a Wasapi el 20/08 pelado
devolvía los chats desde las 7 de la noche del 19 —que es lo que se veía de más
en el módulo— y dejaba fuera los que entraran después de las 7 de la noche del
20.

Así que `listConversations()` traduce el día: pide los días de UTC que lo cubren
—dos, con Bogotá— y descarta por `created_at` lo que caiga fuera. La zona la
pone `WASAPI_TIMEZONE`, que por defecto es `America/Bogota`.

Ninguna de las dos dice **en qué etapa** está cada chat, que es justo el dato.
Para eso hay dos caminos y `server/wasapi.mjs` usa los dos, en este orden:

1. **El tablero entero, de una llamada.** Es lo que pide el propio panel:

   ```
   GET /v3/funnel/{uuid}/stages?perPage=200
       → cada etapa con sus leads: contacto, último mensaje y fechas
   ```

   Con eso se arma el mapa teléfono → etapa de un tirón. Es un endpoint
   interno, no documentado: si Wasapi lo cambia o el token no lo acepta, se cae
   solo al siguiente camino y no se rompe nada.

2. **Uno por uno**, con el endpoint documentado, para los chats que el tablero
   no cubrió —porque una etapa traía más leads de los que caben en una página,
   o porque el tablero no respondió—:

   ```
   GET /v1/funnels/contacts/search?phone=573001234567
       → el lead con su `stage`
   ```

   Cuesta una llamada por contacto, así que va de a cuatro a la vez, con tope
   (`WASAPI_MAX_LOOKUPS`) y guardando lo que responda —incluido «no está en el
   embudo»—. Lo que quede sin comprobar por el tope se avisa en la pantalla, en
   vez de darlo por «en blanco» sin saberlo.

La lectura va **sin** el filtro `status`, a propósito: entran los abiertos, los
que están en espera y los cerrados. El requerimiento decía que el dato solo se
ve en los cerrados, pero en los datos reales hay chats abiertos con etapa —los
mueven en el tablero sin cerrar la conversación—, así que dejarlos fuera sería
perder gestión del día. La pantalla los cuenta por separado y deja filtrar por
estado si se quiere ver solo lo cerrado.

Los teléfonos se comparan sin el 57 del país, igual que en el resto de la
aplicación: la conversación trae `wa_id` (573001234567) y el contacto trae
`country_code` y `phone` por separado.

### El cruce con los SMS

El total del día **no es lo que dejó la campaña**. Las dos líneas se usan
también para otras cosas, así que en esos 60 chats diarios hay conversaciones
que nunca recibieron un SMS y que igual suman en el total y en cada dato.

El cruce las separa: un chat es de la campaña si su número está en alguna
**base de SMS** de SharePoint. Las bases ya están ahí —`SMS Recuperaciones` y
`SMS OUT`—, así que no hace falta pedirle nada a nadie: se bajan las del día y
las de los **dos días anteriores** (`DIAS_DE_BASES`), se les leen los números y
se comparan con el teléfono de cada chat.

Son tres días y no uno porque al que recibe el SMS el lunes lo normal es que
conteste el martes o el miércoles, y ese chat es de la campaña igual. Cuando un
número sale en varias bases manda la más reciente, que es la que explica el
chat de hoy.

**Se leen todas las columnas de teléfono, no una.** Las bases de Recuperaciones
traen tres números del mismo cliente —`number1` en todas las filas, `number2`
en un 43 % y `number3` en un 8 %—, y si contesta por el segundo el chat es de la
campaña igual. Por eso el cruce usa `readAllPhones` y no `readPhones`, que se
queda con una sola columna porque para lo suyo —emparejar el archivo con el
envío de la plataforma— con esa sobra. Una columna cuenta como de teléfonos si
trae celulares en al menos el 5 % de las filas: así entran `number2` y
`number3` y se quedan fuera los celulares sueltos escritos dentro de `NOTAS` o
de `DIRECCION`, que salen en un 1 o 2 %.

**El cruce no mira por cuál línea entró el chat**, a propósito. El SMS de OUT
dice «Escríbenos por WhatsApp» con el enlace `wa.me/573102510887`, que es el
número de **RECU**: las respuestas al SMS de OUT llegan por la línea de
Recuperaciones. Cruzar cada línea contra su propia base dejaría fuera justo esas.

> ⚠️ Medido tres días seguidos, **ningún** chat de la línea OUT cruza con
> ninguna base de SMS: 0 de 113. Los de la línea RECU sí (19 de 30, 6 de 13,
> 7 de 21). O sea que la línea de OUT hoy no es por donde responden los SMS.

### Gestionado, que no es lo mismo que «pasó por agente»

Lo natural sería contar los chats con agente asignado, pero en esta cuenta
Wasapi devuelve `agent` y `agent_id` **siempre en null**: 0 de 63, 0 de 54 y 0
de 60 en tres días seguidos. Con ese solo criterio la cuenta daría cero todos
los días.

Así que se mira lo que la operación sí deja marcado: el chat tiene **dato**
—alguien lo movió en el embudo— o el último mensaje es **de la operación**
(`direction: 'out'`), o sea que se contestó. El agente asignado se sigue
comprobando de primero, así que el día que Wasapi lo devuelva esto se afina
solo sin tocar nada.

La pantalla lo dice cuando pasa: debajo del cruce sale que Wasapi no está
devolviendo el agente de ningún chat de ese día y qué se está contando en su
lugar. La columna «Agente» de la tabla y del Excel se queda como está, con el
nombre cuando lo haya.

### Cómo se autentica

En `WASAPI_TOKEN` va un `Bearer`, y sirve cualquiera de estos dos:

**La llave de API.** Es la buena: no vence. Se saca en `api-docs.wasapi.io` con
«Get API Key», que manda un enlace al correo de la cuenta de Wasapi. Eso es lo
único incómodo: hay que poder abrir ese correo, que suele ser el de la empresa
y no el de quien está montando esto. Normalmente la saca quien administra la
cuenta y la entrega una vez.

**La sesión del panel.** Para cuando no se puede llegar a ese correo. Es lo
mismo que se hace con RealBot: con el panel abierto, F12 → Application →
Cookies → `app.wasapi.io` → `auth.token`, y se copia el valor completo. Wasapi
la guarda con el `Bearer ` puesto y codificada (`Bearer%20eyJ…`); da igual, el
servidor la limpia sola —también si viniera envuelta en un JSON—.

Esta **vence**. Cuando lo haga, el módulo no se queda en un 401 mudo: dice que
la sesión venció y que hay que volver a copiarla. A diferencia de Inalambria,
aquí no se renueva sola: Wasapi no publica un refresh que se pueda usar desde
fuera del panel.

Las dos van al mismo host y con la misma cabecera, así que el código es el
mismo; lo único que cambia es cuánto duran. Solo las lee el servidor: dan
acceso a toda la cuenta de Wasapi, así que van con el mismo cuidado que una
contraseña.

Si algún día ese token no alcanzara para el endpoint del tablero (el `/v3/`),
no pasa nada: el módulo sigue funcionando por el camino de uno en uno, solo que
más lento el primer día. Se nota en la consola de la API, que lo avisa.

### La lectura se guarda por día

Leer un día cuesta varias llamadas, así que el resultado se guarda por fecha los
mismos segundos que el resto (`API_CACHE_MS`). El día de hoy cambia mientras la
operación trabaja, y por eso se relee solo cada 15 segundos; «Actualizar» pide
además la lectura sin caché.

Dos cosas más se guardan aparte, y las dos **caducan** justamente porque la
pantalla lee sola: la etapa que se buscó contacto por contacto
(`WASAPI_STAGE_CACHE_MS`, 2 minutos) y lo que casi nunca cambia —el embudo con
sus etapas y las líneas de la cuenta— (`WASAPI_ACCOUNT_CACHE_MS`, 10 minutos).
Sin eso, un chat que quedó en blanco a las 8 seguiría saliendo en blanco toda la
mañana aunque el asesor ya lo hubiera movido en el tablero.

## RPA Excel y el buzón de los robots

Son dos mitades del mismo camino, y las dos viven en la pantalla **RPA Excel**.

```
Base Plana   ──dividir──►  AuRPA_Buzon/RPA1/entrada  ──►  robot 1
Activos OT                 AuRPA_Buzon/RPA2/entrada  ──►  robot 2
(SharePoint)                                               │
             ◄───unir───   AuRPA_Buzon/RPAn/salida   ◄─────┘
```

La base puede salir de cualquiera de las dos carpetas sueltas —**Base Plana** o
el consolidado de **Activos OT**—, del equipo, o del propio buzón.

**Dividir** parte la base en RPA1, RPA2… con las columnas de la plantilla y
marca la columna «RPA» de cada parte. Cada parte se deja en la carpeta
`entrada` del robot que le toca —el `_RPA1` en RPA1, el `_RPA2` en RPA2—, que
es el paso que antes se hacía copiando archivos a mano.

De ahí en adelante los archivos los mueve **el robot**, no la aplicación:

| Carpeta | Qué hay |
| --- | --- |
| `entrada` | Lo que se le entregó y todavía no ha tomado |
| `trabajando` | Lo que tiene abierto ahora |
| `salida` | Lo que ya terminó. Es lo que se vuelve a unir |
| `estado` | Lo que el robot escribe de cómo va. Se lee tal cual y se muestra |
| `historico` | Lo que cerró |

El tablero de la pantalla (`BuzonPanel`) muestra esas cuentas por robot y se
pone al día solo, como el resto de módulos. Desde ahí, «Usar sus N terminados»
pasa a modo unir con lo que el robot devolvió ya elegido.

**Un robot que no exista se crea al repartir**: dividir en 3 partes teniendo
RPA1 y RPA2 crea RPA3 con sus cinco carpetas. **Y no se reemplaza nada**: si en
la entrada ya hay un archivo con ese nombre, la API responde 409 y lo dice en el
detalle, para que repartir dos veces la misma base no pise lo que el robot ya
tomó.

### Dónde vive el buzón

En `AuRPA_Buzon/`, dentro del proyecto, mientras todo corre en el mismo equipo.
Cuando los robots pasen a otras máquinas basta apuntar `AURPA_BUZON_PATH` a la
carpeta compartida —`\\BPOGS007968\AuRPA_Buzon`— y no hay que tocar nada más.
Lo que hay adentro no se sube al repositorio.

Las rutas se arman siempre con el nombre del robot y de la carpeta validados
(`RPA\d+` y las cinco etapas), y el nombre del archivo no puede traer
separadores: el nombre llega del navegador, y sin eso un `../../.env` escribiría
fuera del buzón.

### Piezas

| Archivo | Rol |
| --- | --- |
| `server/buzon.mjs` | Las carpetas: leerlas, crear un robot, dejar un archivo en su entrada, devolver uno de `salida` |
| `src/services/buzon.ts` | Las llamadas a `/api/buzon` desde el navegador |
| `src/hooks/useBuzon.ts` | El estado del buzón, al día solo cada `VITE_REFRESH_MS` |
| `src/components/BuzonPanel.tsx` | El tablero: qué tiene cada robot en la mano |
| `src/components/RpaFilePicker.tsx` | La pestaña «Buzón AuRPA», de donde se toma lo que hay que unir |
| `src/hooks/useFolderFeed.ts` | Una carpeta suelta de SharePoint: el sondeo, el aviso empujado y el error. De ahí salen `useBasePlana` y `useActivosOt` |

A diferencia de lo que viene de Graph o de las plataformas, **el buzón se lee
sin caché**: son carpetas, leerlas cuesta milisegundos y no hay a quién cansar,
mientras que un archivo que el robot acaba de tomar y todavía se ve esperando
hace dudar de si arrancó.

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
| `AZURE_WRITE_TENANT_ID`, `AZURE_WRITE_CLIENT_ID`, `AZURE_WRITE_CLIENT_SECRET` | El registro con el que se **escribe** en SharePoint, que es otro. Sin esto, crear carpetas y subir archivos falla con 403 |
| `API_PORT` | Puerto de la API, 3001 por defecto |
| `AURPA_BUZON_PATH` | Dónde está el buzón de los robots. Vacío usa la carpeta `AuRPA_Buzon` del proyecto; con los robots en otros equipos, la ruta de red compartida |
| `API_CACHE_MS` | Cuánto se cachea cada lectura del servidor —carpetas, chats de Wasapi, cargas de OCM—, 10000 por defecto. Tiene que quedar por debajo de `VITE_REFRESH_MS` |
| `VITE_REFRESH_MS` | Cada cuánto se pone al día la pantalla sola, 15000 por defecto |
| `WASAPI_STAGE_CACHE_MS` | Cuánto vale la etapa buscada contacto por contacto, 120000 por defecto |
| `WASAPI_ACCOUNT_CACHE_MS` | Cuánto valen el embudo y las líneas de la cuenta, 600000 por defecto |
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
| `WASAPI_TOKEN` | Token de Wasapi: la llave de «Get API Key» de api-docs.wasapi.io, o la cookie `auth.token` del panel si no se puede llegar al correo de la cuenta. **Solo lo lee el servidor**. Sin él el módulo de Wasapi avisa y el resto de la app sigue igual |
| `WASAPI_FUNNEL` | Cuál embudo se lee: su uuid o su nombre. Vacío toma el principal de la cuenta |
| `WASAPI_LINES` | Cómo se llama cada línea, por número: `OUT:573138424338,RECU:573102510887`. En Wasapi las dos se llaman igual, así que sin esto no se distinguen |
| `WASAPI_API_URL` | Base del API de Wasapi, `https://api-ws.wasapi.io/api` por defecto |
| `WASAPI_TIMEZONE` | Zona en la que se cuenta el día, `America/Bogota` por defecto. Wasapi filtra por día de UTC: sin esto el día de hoy arrancaría a las 7 de la noche de ayer |
| `WASAPI_MAX_CHATS` | Tope de chats que se leen de un día, 500 por defecto |
| `WASAPI_MAX_LOOKUPS` | Tope de contactos que se buscan uno por uno en el embudo, 120 por defecto |

El registro necesita permisos de **aplicación** (no delegados) de Microsoft
Graph con consentimiento de administrador. Los que ya tiene son
`Sites.Read.All`, `Sites.Archive.All` y `User.Read.All`.

### Se escribe con un registro distinto del que lee

**Esto ya está resuelto**, y conviene saber por qué es así antes de intentar
simplificarlo. Ninguno de los dos registros sirve para todo:

| | Leer con `search` | Crear y subir |
| --- | --- | --- |
| `AZURE_CLIENT_ID` (el de siempre) | ✅ | ❌ 403 |
| `AZURE_WRITE_CLIENT_ID` (el de tmk-backend) | ❌ 500 | ✅ |

El de escritura está acotado al sitio con `Sites.Selected`, y con ese alcance
el endpoint `search` responde `500 generalException`. Como las carpetas de
canal se leen precisamente con `search` —las bases cuelgan de
«Gestión Mes-Año/día» y recorrer ese árbol serían cientos de llamadas—,
cambiarse del todo al registro de escritura deja la pantalla en blanco.

Así que `graph.mjs` pide dos tokens y usa cada uno donde toca: las lecturas van
con el primero, y todo lo que cambia algo —`graphSend`, o sea crear carpetas y
subir archivos— con el segundo.

La alternativa limpia, el día que alguien quiera un solo registro, es pedirle a
un administrador de Entra ID que le dé escritura al de lectura:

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

Wasapi:
https://app.wasapi.io/chat?contact_uuid=573103889406&from_id=21432

TEXTO DE REQUERIMIENTO:

Implementar wasapi para que lea chats de ese dia (estos son pasaron agente, me de el dato de cada chat, ya sea efectivo, venta cantada, interesados o en blanco(Este dato solo aparece en chat cerrados en la parte superior del nombre)) Me los de en una lista que pueda filtrar para sacar cada dato, puede ser un modulo, o una seccion en el dashboard, tu decides.