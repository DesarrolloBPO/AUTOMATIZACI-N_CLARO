import { createServer } from 'node:http'

import { FLAT_BASE_PATH, FLAT_BASE_URL, folders } from './folders.mjs'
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
import { checkOcmConfig, getLoadRecords, listLoads } from './ocm.mjs'
import {
  checkRealbotConfig,
  getBulkSend,
  listBulkSends,
  startBulkSendWatcher,
} from './realbot.mjs'

const PORT = Number(process.env.API_PORT ?? 3001)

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

/** El resultado se guarda un rato: recargar la página no vuelve a pegarle a Graph */
const CACHE_MS = Number(process.env.API_CACHE_MS ?? 60_000)

let cache = { at: 0, payload: null }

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
  if (!force && cache.payload && Date.now() - cache.at < CACHE_MS) {
    return sendJson(response, 200, { ...cache.payload, fromCache: true })
  }

  const results = await runPooled(
    folders,
    (folder) => listFolderFiles(folder.drivePath),
    MAX_PARALELO,
  )

  const payload = {
    folders: folders.map((folder, index) => {
      const result = results[index]

      return {
        ...folder,
        files: result.status === 'fulfilled' ? result.value : [],
        error:
          result.status === 'rejected'
            ? (result.reason?.message ?? 'No se pudo leer la carpeta.')
            : null,
      }
    }),
    syncedAt: new Date().toISOString(),
  }

  cache = { at: Date.now(), payload }

  sendJson(response, 200, { ...payload, fromCache: false })
}

/** Caché aparte de la de los canales: son carpetas distintas */
let flatCache = { at: 0, payload: null }

/**
 * Archivos de la carpeta de bases planas, que es de donde RPA Excel toma lo
 * que divide y lo que une.
 */
async function handleFlatBase(response, { force }) {
  if (!force && flatCache.payload && Date.now() - flatCache.at < CACHE_MS) {
    return sendJson(response, 200, { ...flatCache.payload, fromCache: true })
  }

  const payload = {
    name: 'Base Plana',
    url: FLAT_BASE_URL,
    files: await listFolderFiles(FLAT_BASE_PATH),
    syncedAt: new Date().toISOString(),
  }

  flatCache = { at: Date.now(), payload }

  sendJson(response, 200, { ...payload, fromCache: false })
}

/** Las cargas de OCM cambian poco: se guardan como las carpetas */
let ocmCache = { at: 0, payload: null }

async function handleOcmLoads(response, { force }) {
  if (!force && ocmCache.payload && Date.now() - ocmCache.at < CACHE_MS) {
    return sendJson(response, 200, { ...ocmCache.payload, fromCache: true })
  }

  const payload = { loads: await listLoads(), syncedAt: new Date().toISOString() }

  ocmCache = { at: Date.now(), payload }

  sendJson(response, 200, { ...payload, fromCache: false })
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
 * en la tabla sin tener que esperar el minuto.
 */
async function handleUpload(request, response, itemId, name) {
  if (!name) {
    return sendJson(response, 400, { error: 'Falta el nombre del archivo.' })
  }

  const buffer = await readBody(request)

  const item = await uploadBesideItem(itemId, name, buffer)

  cache = { at: 0, payload: null }
  flatCache = { at: 0, payload: null }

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
        // RealBot es opcional: sin token la app funciona, solo que la hora
        // de los envíos de WhatsApp queda en la del marcado
        realbot: { missing: checkRealbotConfig() },
        // OCM también: sin token Tipificaciones sigue aceptando archivos del
        // equipo, solo que no muestra las cargas del marcador
        ocm: { missing: checkOcmConfig() },
        // Y Inalambria: sin llave los SMS quedan con la hora del marcado
        inalambria: { missing: checkInalambriaConfig() },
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

    if (url.pathname === '/api/ocm/loads') {
      return await handleOcmLoads(response, {
        force: url.searchParams.get('force') === '1',
      })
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

    if (url.pathname === '/api/folders') {
      return await handleFolders(response, {
        force: url.searchParams.get('force') === '1',
      })
    }

    if (url.pathname === '/api/base-plana') {
      return await handleFlatBase(response, {
        force: url.searchParams.get('force') === '1',
      })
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
