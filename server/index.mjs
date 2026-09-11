import { readFile } from 'node:fs/promises'
import { createServer } from 'node:http'

import {
  BUZON_MODO,
  BUZON_PATH,
  checkBuzonConfig,
  deliver,
  listBuzon,
  readBuzonFile,
} from './buzon.mjs'
import {
  ACTIVOS_OT_PATH,
  ACTIVOS_OT_URL,
  FLAT_BASE_PATH,
  FLAT_BASE_URL,
  folders,
} from './folders.mjs'
import {
  checkConfig,
  downloadFile,
  listFolderFiles,
  uploadBesideItem,
} from './graph.mjs'
import {
  checkInalambriaConfig,
  getSmsSendDetail,
  listSmsSends,
} from './inalambria.mjs'
import { listCampaigns, runReport } from './informes-ocm.mjs'
import { checkOcmConfig, getLoadRecords, listLoads } from './ocm.mjs'
import {
  checkRealbotConfig,
  getBulkSend,
  listBulkSends,
  startBulkSendWatcher,
} from './realbot.mjs'
import { checkWasapiConfig, listDayChats, wasapiToday } from './wasapi.mjs'
import { ID_ACTIVOS_OT, ID_BASE_PLANA, vigilar } from './watch.mjs'

const PORT = Number(process.env.API_PORT ?? 3001)

/**
 * Cuándo arrancó esta API.
 *
 * Va en /api/health para que el navegador sepa si sigue hablando con el mismo
 * servidor. Cortes lo usa para guardar lo que se desmarcó en pantalla: mientras
 * la API sea la misma, la selección aguanta recargas y salidas del módulo; si
 * se reinicia, se empieza de cero. Es lo que se pidió: que reiniciar la página
 * no borre nada y reiniciar la API sí.
 */
const ARRANQUE = new Date().toISOString()

/**
 * API local que habla con Microsoft Graph.
 *
 * El secreto de Azure vive aquí y nunca sale hacia el navegador: ese token da
 * lectura sobre todo SharePoint del tenant, así que no puede estar en el
 * frontend, donde cualquiera lo vería desde las herramientas de desarrollo.
 */

function sendJson(response, status, body) {
  const payload = JSON.stringify(body)

  response.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(payload),
  })
  response.end(payload)
}

/** Graph rechaza las peticiones si van muchas a la vez */
const MAX_PARALELO = 2

/**
 * El resultado se guarda un rato: recargar la página no vuelve a pegarle a
 * Graph, y las pestañas abiertas comparten una sola lectura en vez de una cada
 * una.
 *
 * Tiene que quedar **por debajo** del sondeo de la pantalla
 * (`VITE_REFRESH_MS`, 15 s): si fueran iguales, un sondeo podría caer dentro de
 * la ventana y lo nuevo tardaría hasta dos vueltas en verse. Con 10 s, cada
 * sondeo la encuentra vencida y relee, así que un envío aparece en unos 15
 * segundos.
 */
const CACHE_MS = Number(process.env.API_CACHE_MS ?? 10_000)

/**
 * Lo ya leído, por clave: las carpetas, los chats de cada día, las cargas de
 * OCM, la carpeta de bases planas.
 *
 * Responde con lo que hay y **se pone al día por detrás**. Es lo que permite
 * que la pantalla sondee cada pocos segundos sin quedarse esperando: leer un
 * día de Wasapi cuesta unos doce segundos —el tablero del embudo es lento—, así
 * que si cada sondeo esperara la lectura, la pantalla viviría cargando. Así el
 * sondeo responde al instante con lo último que se sabe y la lectura nueva la
 * recibe el sondeo siguiente.
 *
 * Y de una misma clave se lee una sola vez a la vez: diez pestañas abiertas —o
 * el sondeo pisándose con el botón «Actualizar»— comparten esa lectura en vez
 * de disparar diez contra Graph o contra Wasapi.
 */
const cachés = new Map()

function entradaDe(clave) {
  let entrada = cachés.get(clave)

  if (!entrada) {
    entrada = { at: 0, payload: null, enVuelo: null }
    cachés.set(clave, entrada)
  }

  return entrada
}

/** Relee, o se cuelga de la lectura que ya iba en camino */
function releer(entrada, leer) {
  entrada.enVuelo ??= (async () => {
    try {
      const payload = { ...(await leer()), syncedAt: new Date().toISOString() }

      entrada.at = Date.now()
      entrada.payload = payload

      return payload
    } finally {
      entrada.enVuelo = null
    }
  })()

  return entrada.enVuelo
}

/**
 * Sirve una lectura guardada y relee cuando ya está vieja.
 *
 * La primera vez —y con `force`, que es el botón «Actualizar»— se espera la
 * lectura, porque no hay nada que mostrar mientras tanto. De ahí en adelante se
 * responde con lo guardado, y si pasó de `CACHE_MS` se dispara la relectura por
 * detrás. `stale` dice si lo que va es lo de antes mientras se relee.
 */
async function servirConCache(response, clave, leer, { force = false } = {}) {
  const entrada = entradaDe(clave)

  if (force || !entrada.payload) {
    return sendJson(response, 200, {
      ...(await releer(entrada, leer)),
      fromCache: false,
    })
  }

  const fresca = Date.now() - entrada.at < CACHE_MS

  if (!fresca) {
    // Quien pidió no espera esto. Si falla se queda lo de antes, que es mejor
    // que una pantalla en blanco, y el siguiente sondeo lo vuelve a intentar
    releer(entrada, leer).catch((cause) => {
      console.warn(`[api] No se pudo releer «${clave}»: ${cause.message}`)
    })
  }

  sendJson(response, 200, {
    ...entrada.payload,
    fromCache: true,
    stale: !fresca,
  })
}

/**
 * Las carpetas que no son de canal, con la clave de caché de cada una.
 *
 * Son las dos de las que RPA Excel toma lo que divide —bases planas y el
 * consolidado de Activos OT—, y no entran por /api/folders para que no
 * aparezcan en las tablas de envíos del panel.
 */
const CARPETAS_SUELTAS = [
  ['base-plana', ID_BASE_PLANA],
  ['activos-ot', ID_ACTIVOS_OT],
]

/** Lo guardado deja de valer: la próxima lectura vuelve a preguntar */
function invalidar(clave) {
  cachés.delete(clave)
}

/**
 * Los navegadores que están escuchando /api/events.
 *
 * Es por donde la API cuenta que entró un archivo, en vez de esperar a que la
 * pantalla vuelva a preguntar. Mientras haya al menos uno, el vigilante del
 * delta corre; cuando se va el último, se apaga.
 */
const clientes = new Set()

/** Cómo apagar el vigilante cuando se va el último navegador */
let dejarDeVigilar = null

/**
 * Lo que trajo el delta hace poco, por id de archivo.
 *
 * Es la red de seguridad entre un aviso y la lectura de fondo siguiente: el
 * archivo ya está en la tabla porque lo empujó el delta, y si la relectura
 * llegara sin él —el índice de búsqueda de SharePoint tarda minutos en
 * enterarse— desaparecería de golpe. Así se vuelve a poner encima de cada
 * lectura hasta que la carpeta lo devuelva por su cuenta.
 */
const recientes = new Map()

/** Cuánto se sostiene un archivo del delta sobre lo que devuelve `search` */
const VENTANA_RECIENTES_MS = 10 * 60 * 1000

function podarRecientes(ahora) {
  for (const [id, cambio] of recientes) {
    if (ahora - cambio.at > VENTANA_RECIENTES_MS) recientes.delete(id)
  }
}

/**
 * Mete los cambios del delta en una lista de archivos, del más reciente al más
 * antiguo, que es como los devuelve Graph.
 */
function fusionar(files, cambios) {
  const tocados = new Set(cambios.map((cambio) => cambio.item.id))
  const lista = files.filter((file) => !tocados.has(file.id))

  for (const cambio of cambios) {
    // Lo borrado ya salió con el filtro. Del resto solo entran archivos: las
    // carpetas del día no se muestran
    if (!cambio.eliminado && cambio.item.file) lista.push(cambio.item)
  }

  return lista.sort(
    (a, b) =>
      new Date(b.lastModifiedDateTime) - new Date(a.lastModifiedDateTime),
  )
}

/** Lo que el delta vio hace poco en una carpeta, encima de lo que se leyó */
function aplicarRecientes(folderId, files) {
  const propios = [...recientes.values()].filter(
    (cambio) => cambio.folderId === folderId,
  )

  return propios.length ? fusionar(files, propios) : files
}

/**
 * Mete el archivo en lo ya guardado, sin releer la carpeta.
 *
 * Es lo que vuelve inmediato el aviso: el delta trae el driveItem completo, así
 * que cuando la pantalla pregunte —en cuanto reciba el evento— la caché ya lo
 * tiene, y no hay que esperar ni a `search` ni a la ventana de la caché.
 *
 * `entrada.at` se deja como estaba a propósito: la relectura de fondo sigue
 * cayendo cuando le toca y reconcilia lo que haya pasado por otro lado.
 */
function mezclarEnCache(cambios) {
  const porCarpeta = new Map()

  for (const cambio of cambios) {
    const lista = porCarpeta.get(cambio.folderId) ?? []

    lista.push(cambio)
    porCarpeta.set(cambio.folderId, lista)
  }

  const syncedAt = new Date().toISOString()
  const carpetas = cachés.get('folders')

  if (carpetas?.payload) {
    carpetas.payload = {
      ...carpetas.payload,
      folders: carpetas.payload.folders.map((folder) => {
        const propios = porCarpeta.get(folder.id)

        return propios
          ? { ...folder, files: fusionar(folder.files, propios) }
          : folder
      }),
      syncedAt,
    }
  }

  // Las carpetas que van por su lado, cada una con su propia clave de caché
  for (const [clave, folderId] of CARPETAS_SUELTAS) {
    const entrada = cachés.get(clave)
    const propios = porCarpeta.get(folderId)

    if (!entrada?.payload || !propios) continue

    entrada.payload = {
      ...entrada.payload,
      files: fusionar(entrada.payload.files, propios),
      syncedAt,
    }
  }
}

/** Llega un cambio del vigilante: se guarda, se mezcla y se avisa */
function alCambiar(cambios) {
  const ahora = Date.now()

  podarRecientes(ahora)

  for (const cambio of cambios) {
    recientes.set(cambio.item.id, { ...cambio, at: ahora })
  }

  mezclarEnCache(cambios)

  // El archivo va **dentro** del aviso. Antes solo se decía qué carpeta
  // cambió y la pantalla volvía a pedir /api/folders, que es casi un mega de
  // JSON: una vuelta entera de más para pintar un archivo que ya teníamos aquí
  const data = JSON.stringify({ cambios })

  for (const cliente of clientes) {
    cliente.write(`event: cambio\ndata: ${data}\n\n`)
  }
}

/**
 * El canal por el que la API avisa de los cambios: SSE, una conexión que se
 * queda abierta y por la que solo baja texto.
 *
 * Se prefiere a un websocket porque el aviso va en un solo sentido —la API
 * cuenta, el navegador escucha— y porque `EventSource` reconecta solo cuando
 * se cae, que aquí pasa cada vez que se reinicia la API.
 */
function abrirEventos(request, response) {
  response.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    // Sin esto, un proxy por medio puede quedarse el flujo esperando a llenar
    // un buffer que nunca se llena
    'X-Accel-Buffering': 'no',
  })

  // El aviso vale por lo pronto que llega: no hay que esperar a juntar bytes
  response.socket?.setNoDelay(true)
  request.socket.setTimeout(0)

  response.write(': conectado\n\n')

  clientes.add(response)

  if (clientes.size === 1) dejarDeVigilar = vigilar(alCambiar)

  // Una línea de nada cada tanto, para que ni el navegador ni un proxy den la
  // conexión por muerta
  const latido = setInterval(() => response.write(': latido\n\n'), 20_000)

  const cerrar = () => {
    clearInterval(latido)

    if (!clientes.delete(response)) return

    if (!clientes.size && dejarDeVigilar) {
      dejarDeVigilar()
      dejarDeVigilar = null
    }
  }

  request.on('close', cerrar)
  response.on('close', cerrar)
}


/** Ejecuta las tareas de a pocas, para no chocar con el límite de Graph */
async function runPooled(items, worker, size) {
  const results = new Array(items.length)
  let next = 0

  async function consume() {
    while (next < items.length) {
      const index = next++

      results[index] = await worker(items[index]).then(
        (value) => ({ status: 'fulfilled', value }),
        (reason) => ({ status: 'rejected', reason }),
      )
    }
  }

  await Promise.all(
    Array.from({ length: Math.min(size, items.length) }, consume),
  )

  return results
}

async function handleFolders(response, { force }) {
  return servirConCache(
    response,
    'folders',
    async () => {
      const results = await runPooled(
        folders,
        (folder) => listFolderFiles(folder.drivePath),
        MAX_PARALELO,
      )

      return {
        folders: folders.map((folder, index) => {
          const result = results[index]

          return {
            ...folder,
            files:
              result.status === 'fulfilled'
                ? aplicarRecientes(folder.id, result.value)
                : [],
            error:
              result.status === 'rejected'
                ? (result.reason?.message ?? 'No se pudo leer la carpeta.')
                : null,
          }
        }),
      }
    },
    { force },
  )
}

/**
 * Los chats de Wasapi, guardados por día.
 *
 * Leer un día cuesta varias llamadas —los chats por páginas, el tablero entero
 * del embudo y, para los que el tablero no cubra, una búsqueda por contacto—,
 * y en total son unos doce segundos. Por eso la clave lleva la fecha y por eso
 * el día de hoy se relee por detrás mientras la pantalla ve lo anterior.
 */
async function handleWasapiChats(response, { date, force }) {
  return servirConCache(response, `wasapi:${date}`, () => listDayChats(date), {
    force,
  })
}

/**
 * Archivos de la carpeta de bases planas, que es de donde RPA Excel toma lo
 * que divide y lo que une. Va aparte de la de los canales: son carpetas
 * distintas.
 */
async function handleFlatBase(response, { force }) {
  return servirConCache(
    response,
    'base-plana',
    async () => ({
      name: 'Base Plana',
      url: FLAT_BASE_URL,
      files: aplicarRecientes(
        ID_BASE_PLANA,
        await listFolderFiles(FLAT_BASE_PATH),
      ),
    }),
    { force },
  )
}

/**
 * Archivos del consolidado de «Activos OT», la otra carpeta de la que salen
 * bases para repartir. Se lee igual que la de bases planas.
 */
async function handleActivosOt(response, { force }) {
  return servirConCache(
    response,
    'activos-ot',
    async () => ({
      name: 'Activos OT',
      url: ACTIVOS_OT_URL,
      files: aplicarRecientes(
        ID_ACTIVOS_OT,
        await listFolderFiles(ACTIVOS_OT_PATH),
      ),
    }),
    { force },
  )
}

/** Las cargas de OCM, guardadas como las carpetas */
async function handleOcmLoads(response, { force }) {
  return servirConCache(
    response,
    'ocm-loads',
    async () => ({ loads: await listLoads() }),
    { force },
  )
}

/**
 * Los registros de una carga, ya en filas.
 *
 * Se entregan como una hoja —encabezados y filas— y no como la lista de objetos
 * que devuelve OCM, para que Tipificaciones los trate igual que a un Excel
 * cargado desde el equipo.
 */
async function handleOcmRecords(response, idload, skill) {
  if (!skill) {
    return sendJson(response, 400, {
      error: 'Falta el skill de la carga: la consulta de OCM lo necesita.',
    })
  }

  const records = await getLoadRecords(idload, skill)

  // Las columnas salen de recorrer todos los registros y no solo del primero:
  // OCM omite las que van en null, así que un registro puede traer menos
  const headers = []
  const seen = new Set()

  for (const record of records) {
    for (const key of Object.keys(record)) {
      if (seen.has(key)) continue

      seen.add(key)
      headers.push(key)
    }
  }

  sendJson(response, 200, {
    headers,
    rows: records.map((record) => headers.map((key) => record[key] ?? null)),
    syncedAt: new Date().toISOString(),
  })
}

/** Las campañas de OCM, que es lo primero que se elige en Cortes */
async function handleCampanas(response, { force }) {
  return servirConCache(
    response,
    'ocm-campanas',
    async () => ({ campaigns: await listCampaigns() }),
    { force },
  )
}

/**
 * Un informe del panel de OCM, con sus filas tal cual.
 *
 * Se guarda por informe **y por parámetros**: un corte del día se mira varias
 * veces seguidas —se genera, se revisa, se vuelve a generar— y cada vuelta son
 * miles de registros que OCM tiene que juntar. Cambiar la campaña o el rango de
 * fechas es otra clave, así que nunca se responde lo de otro día.
 */
async function handleInforme(response, informe, params, { force }) {
  const clave = `ocm-informe:${informe}:${JSON.stringify(params)}`

  return servirConCache(
    response,
    clave,
    async () => ({ informe, params, rows: await runReport(informe, params) }),
    { force },
  )
}

/**
 * Cómo está el buzón de los robots.
 *
 * Sin caché, a diferencia de lo que viene de Graph o de las plataformas: son
 * carpetas, leerlas cuesta milisegundos y no hay a quién cansar. Lo que sí
 * importa es que un archivo que el robot acaba de tomar se vea tomado ya.
 */
async function handleBuzon(response) {
  sendJson(response, 200, {
    ...(await listBuzon()),
    syncedAt: new Date().toISOString(),
  })
}

/** Deja una parte en la entrada del robot al que le tocó */
async function handleDeliver(request, response, rpa, name) {
  if (!name) {
    return sendJson(response, 400, { error: 'Falta el nombre del archivo.' })
  }

  const file = await deliver(rpa, name, await readBody(request))

  sendJson(response, 201, {
    rpa: file.rpa,
    stage: file.stage,
    name: file.name,
    size: file.size,
    modifiedAt: file.modifiedAt,
  })
}

/**
 * La planilla de los cortes, la que se llena con la gestión de OCM.
 *
 * Vive en disco y no dentro de la aplicación: es el archivo de la operación
 * —con sus dinámicas, su segmentación y sus fórmulas hacia el OneDrive—, pesa
 * unos megas y lo cambian ellos. Se sirve desde aquí para que el módulo la
 * traiga sola; el que quiera usar otra la elige desde la pantalla.
 */
const PLANTILLA_CORTES =
  process.env.CORTES_PLANTILLA ?? 'Cortes/CORTES (1).xlsx'

async function handlePlantillaCortes(response) {
  let buffer

  try {
    buffer = await readFile(PLANTILLA_CORTES)
  } catch {
    return sendJson(response, 503, {
      error:
        `No se encontró la planilla de cortes en «${PLANTILLA_CORTES}». ` +
        'Ponla ahí o apunta CORTES_PLANTILLA en el .env al archivo, y ' +
        'mientras tanto elige el Excel a mano en la pantalla.',
    })
  }

  response.writeHead(200, {
    'Content-Type':
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Length': buffer.length,
  })
  response.end(buffer)
}

/** Un archivo del buzón: lo que el robot devolvió, para volver a unirlo */
async function handleBuzonFile(response, rpa, stage, name) {
  const file = await readBuzonFile(rpa, stage, name)

  response.writeHead(200, {
    'Content-Type': file.mimeType,
    'Content-Length': file.buffer.length,
    'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(file.name)}`,
  })
  response.end(file.buffer)
}

async function handleFileContent(response, itemId) {
  const file = await downloadFile(itemId)

  response.writeHead(200, {
    'Content-Type': file.mimeType,
    'Content-Length': file.buffer.length,
    'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(file.name)}`,
  })
  response.end(file.buffer)
}

/** Junta el cuerpo de la petición, que llega en pedazos */
async function readBody(request, max = 60 * 1024 * 1024) {
  const chunks = []
  let size = 0

  for await (const chunk of request) {
    size += chunk.length

    if (size > max) {
      const error = new Error('El archivo es demasiado grande.')
      error.status = 413

      throw error
    }

    chunks.push(chunk)
  }

  return Buffer.concat(chunks)
}

/**
 * Sube un lote a la carpeta del archivo del que salió.
 *
 * Al subir algo cambia lo que hay en SharePoint, así que se vacía la caché:
 * el siguiente /api/folders vuelve a preguntarle a Graph y el lote aparece
 * en la tabla de una, sin esperar a que caduque ni a que la relea el sondeo.
 */
async function handleUpload(request, response, itemId, name) {
  if (!name) {
    return sendJson(response, 400, { error: 'Falta el nombre del archivo.' })
  }

  const buffer = await readBody(request)

  const item = await uploadBesideItem(itemId, name, buffer)

  invalidar('folders')
  invalidar('base-plana')
  invalidar('activos-ot')

  sendJson(response, 201, {
    id: item?.id ?? null,
    name: item?.name ?? name,
    webUrl: item?.webUrl ?? null,
  })
}

const server = createServer(async (request, response) => {
  const url = new URL(request.url, `http://localhost:${PORT}`)

  // Solo se sirve al frontend de Vite, que corre en otro puerto
  response.setHeader('Access-Control-Allow-Origin', '*')
  response.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  response.setHeader('Access-Control-Allow-Headers', 'Content-Type')

  if (request.method === 'OPTIONS') {
    response.writeHead(204)

    return response.end()
  }

  try {
    if (url.pathname === '/api/health') {
      const missing = checkConfig()

      return sendJson(response, missing.length ? 500 : 200, {
        ok: missing.length === 0,
        missing,
        // Cambia en cada reinicio de la API; ver ARRANQUE
        arranque: ARRANQUE,
        // RealBot es opcional: sin token la app funciona, solo que la hora
        // de los envíos de WhatsApp queda en la del marcado
        realbot: { missing: checkRealbotConfig() },
        // OCM también: sin token Tipificaciones sigue aceptando archivos del
        // equipo, solo que no muestra las cargas del marcador
        ocm: { missing: checkOcmConfig() },
        // Y Inalambria: sin llave los SMS quedan con la hora del marcado
        inalambria: { missing: checkInalambriaConfig() },
        // Wasapi también es opcional: sin token el módulo de chats avisa y el
        // resto de la aplicación sigue igual
        wasapi: { missing: checkWasapiConfig() },
        // El buzón de los robots. Aquí no faltan credenciales: lo que puede
        // fallar es la carpeta, típicamente una ruta de red sin montar
        buzon: { modo: BUZON_MODO, path: BUZON_PATH, missing: checkBuzonConfig() },
      })
    }

    if (url.pathname === '/api/inalambria/sends') {
      return sendJson(response, 200, {
        sends: await listSmsSends({
          date: url.searchParams.get('date') ?? undefined,
        }),
        syncedAt: new Date().toISOString(),
      })
    }

    const smsDetailMatch = url.pathname.match(
      /^\/api\/inalambria\/sends\/([^/]+)$/,
    )

    // El detalle trae los números a los que salió la base: con eso se sabe qué
    // archivo de SharePoint fue, sin depender de que las cantidades cuadren
    if (smsDetailMatch) {
      return sendJson(
        response,
        200,
        await getSmsSendDetail(decodeURIComponent(smsDetailMatch[1])),
      )
    }

    // Los chats de Wasapi de un día, cada uno con su dato del embudo
    if (url.pathname === '/api/wasapi/chats') {
      return await handleWasapiChats(response, {
        date: url.searchParams.get('date') ?? wasapiToday(),
        force: url.searchParams.get('force') === '1',
      })
    }

    if (url.pathname === '/api/ocm/loads') {
      return await handleOcmLoads(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    // Las campañas y los informes del panel: lo que arma el módulo de Cortes
    // La planilla del corte, para llenarla con la gestión en el navegador
    if (url.pathname === '/api/cortes/plantilla') {
      return await handlePlantillaCortes(response)
    }

    if (url.pathname === '/api/ocm/campanas') {
      return await handleCampanas(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    const informeMatch = url.pathname.match(/^\/api\/ocm\/informes\/([^/]+)$/)

    if (informeMatch) {
      // Los parámetros del informe van en la consulta con su propio nombre
      // (`idcampaign`, `fromDate`, `toDate`), que es como los pide OCM: así una
      // ruta sola sirve para informes que no llevan los mismos
      const params = Object.fromEntries(
        [...url.searchParams].filter(([name]) => name !== 'force'),
      )

      return await handleInforme(
        response,
        decodeURIComponent(informeMatch[1]),
        params,
        { force: url.searchParams.get('force') === '1' },
      )
    }

    const ocmRecordsMatch = url.pathname.match(
      /^\/api\/ocm\/loads\/([^/]+)\/records$/,
    )

    if (ocmRecordsMatch) {
      return await handleOcmRecords(
        response,
        decodeURIComponent(ocmRecordsMatch[1]),
        url.searchParams.get('skill'),
      )
    }

    if (url.pathname === '/api/realbot/bulk-sends') {
      const sends = await listBulkSends({
        date: url.searchParams.get('date') ?? undefined,
      })

      return sendJson(response, 200, {
        sends,
        syncedAt: new Date().toISOString(),
      })
    }

    const bulkSendMatch = url.pathname.match(
      /^\/api\/realbot\/bulk-sends\/([^/]+)$/,
    )

    if (bulkSendMatch) {
      return sendJson(
        response,
        200,
        await getBulkSend(
          decodeURIComponent(bulkSendMatch[1]),
          url.searchParams.get('date') ?? undefined,
        ),
      )
    }

    // El canal de avisos: se queda abierto y por él bajan los cambios
    if (url.pathname === '/api/events') {
      return abrirEventos(request, response)
    }

    if (url.pathname === '/api/folders') {
      return await handleFolders(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    if (url.pathname === '/api/activos-ot') {
      return await handleActivosOt(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    if (url.pathname === '/api/base-plana') {
      return await handleFlatBase(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    // El buzón de los robots: qué tiene cada RPA en cada carpeta
    if (url.pathname === '/api/buzon') {
      return await handleBuzon(response)
    }

    const deliverMatch = url.pathname.match(/^\/api\/buzon\/([^/]+)\/entrada$/)

    if (deliverMatch && request.method === 'POST') {
      return await handleDeliver(
        request,
        response,
        decodeURIComponent(deliverMatch[1]),
        url.searchParams.get('name'),
      )
    }

    const buzonFileMatch = url.pathname.match(
      /^\/api\/buzon\/([^/]+)\/([^/]+)\/([^/]+)\/content$/,
    )

    if (buzonFileMatch) {
      return await handleBuzonFile(
        response,
        decodeURIComponent(buzonFileMatch[1]),
        decodeURIComponent(buzonFileMatch[2]),
        decodeURIComponent(buzonFileMatch[3]),
      )
    }

    const uploadMatch = url.pathname.match(/^\/api\/files\/([^/]+)\/siblings$/)

    if (uploadMatch && request.method === 'POST') {
      return await handleUpload(
        request,
        response,
        decodeURIComponent(uploadMatch[1]),
        url.searchParams.get('name'),
      )
    }

    const fileMatch = url.pathname.match(/^\/api\/files\/([^/]+)\/content$/)

    if (fileMatch) {
      return await handleFileContent(
        response,
        decodeURIComponent(fileMatch[1]),
      )
    }

    return sendJson(response, 404, { error: 'Ruta no encontrada' })
  } catch (error) {
    console.error('[api]', error.message)

    return sendJson(response, error.status ?? 500, {
      error: error.message ?? 'Error inesperado',
    })
  }
})

const missing = checkConfig()

if (missing.length) {
  console.error(
    `[api] Faltan variables en .env: ${missing.join(', ')}\n` +
      '[api] El servidor arranca igual, pero /api/folders va a fallar.',
  )
}

server.listen(PORT, () => {
  console.log(`[api] Escuchando en http://localhost:${PORT}`)

  // RealBot no publica la hora de fin de los envíos: hay que verlos terminar.
  // Por eso esto arranca con el servidor y no cuando alguien abre la página.
  startBulkSendWatcher()
})
