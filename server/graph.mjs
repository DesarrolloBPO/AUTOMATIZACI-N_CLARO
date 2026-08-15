import { SHAREPOINT_HOSTNAME, SHAREPOINT_SITE_PATH } from './folders.mjs'

const GRAPH_BASE = process.env.GRAPH_BASE_URL ?? 'https://graph.microsoft.com/v1.0'

const TENANT_ID = process.env.AZURE_TENANT_ID
const CLIENT_ID = process.env.AZURE_CLIENT_ID
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET

/** Falta configuración: mejor decirlo al arrancar que fallar en cada petición */
export function checkConfig() {
  const missing = [
    ['AZURE_TENANT_ID', TENANT_ID],
    ['AZURE_CLIENT_ID', CLIENT_ID],
    ['AZURE_CLIENT_SECRET', CLIENT_SECRET],
  ]
    .filter(([, value]) => !value)
    .map(([name]) => name)

  return missing
}

/**
 * Token de aplicación, cacheado hasta poco antes de expirar.
 * Es autenticación de aplicación (client credentials): la app lee SharePoint
 * con sus propios permisos, sin que ningún usuario inicie sesión.
 */
let cached = { token: null, expiresAt: 0 }

async function getToken() {
  if (cached.token && Date.now() < cached.expiresAt) {
    return cached.token
  }

  const response = await fetch(
    `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        grant_type: 'client_credentials',
        scope: 'https://graph.microsoft.com/.default',
      }),
    },
  )

  const data = await response.json()

  if (!response.ok) {
    const detail = (data.error_description ?? data.error ?? '')
      .split('Trace ID')[0]
      .trim()

    throw new Error(`No se pudo obtener el token de Azure: ${detail}`)
  }

  cached = {
    token: data.access_token,
    // Un minuto de margen para no usar un token que expira en el camino
    expiresAt: Date.now() + (data.expires_in - 60) * 1000,
  }

  return cached.token
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

/**
 * GET contra Graph, reintentando cuando responde 429 (throttling) o 503.
 * Graph limita las peticiones seguidas: al leer varias carpetas a la vez
 * rechaza algunas, y hay que esperar lo que indique Retry-After.
 */
async function graphGet(url, attempt = 0) {
  const token = await getToken()

  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${token}`, Accept: 'application/json' },
  })

  if (response.status === 429 || response.status === 503) {
    if (attempt >= 4) {
      const error = new Error(
        'Microsoft Graph está limitando las peticiones. Intenta de nuevo en un momento.',
      )
      error.status = 429

      throw error
    }

    const retryAfter = Number(response.headers.get('retry-after'))
    const wait = Number.isFinite(retryAfter) && retryAfter > 0
      ? retryAfter * 1000
      : 2 ** attempt * 1000

    await sleep(wait)

    return graphGet(url, attempt + 1)
  }

  if (!response.ok) {
    const body = await response.json().catch(() => null)

    const error = new Error(
      body?.error?.message ?? `Graph respondió ${response.status}`,
    )
    error.status = response.status

    throw error
  }

  return response.json()
}

/**
 * Escritura contra Graph (PUT/POST), con el mismo reintento que graphGet.
 * El cuerpo va como bytes: los archivos se suben tal cual se generaron.
 */
async function graphSend(url, { method, body, contentType }, attempt = 0) {
  const token = await getToken()

  const response = await fetch(url, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': contentType ?? 'application/octet-stream',
    },
    body,
  })

  if (response.status === 429 || response.status === 503) {
    if (attempt >= 4) {
      const error = new Error(
        'Microsoft Graph está limitando las peticiones. Intenta de nuevo en un momento.',
      )
      error.status = 429

      throw error
    }

    const retryAfter = Number(response.headers.get('retry-after'))
    const wait = Number.isFinite(retryAfter) && retryAfter > 0
      ? retryAfter * 1000
      : 2 ** attempt * 1000

    await sleep(wait)

    return graphSend(url, { method, body, contentType }, attempt + 1)
  }

  if (!response.ok) {
    const detail = await response.json().catch(() => null)

    const error = new Error(
      subirMensaje(response.status, detail?.error?.message),
    )
    error.status = response.status

    throw error
  }

  return response.json()
}

/**
 * Traduce el error de Graph al motivo real, que casi siempre es el permiso.
 * La app se autentica como aplicación y de fábrica solo tiene lectura.
 */
function subirMensaje(status, mensaje) {
  if (status === 403) {
    return (
      'SharePoint no deja escribir: la aplicación de Azure solo tiene permiso ' +
      'de lectura. Hay que concederle escritura sobre el sitio ' +
      '(Sites.Selected con rol «write») desde Entra ID.'
    )
  }

  if (status === 409) {
    return 'Ya existe un archivo con ese nombre en la carpeta.'
  }

  return mensaje ?? `Graph respondió ${status}`
}

/** Recorre todas las páginas de una colección */
async function graphGetAll(url) {
  const items = []
  let next = url

  while (next) {
    const page = await graphGet(next)

    items.push(...page.value)
    next = page['@odata.nextLink']
  }

  return items
}

/** Cada segmento por separado para no romper las barras de la ruta */
function encodePath(path) {
  return path
    .split('/')
    .filter(Boolean)
    .map((segment) => encodeURIComponent(segment))
    .join('/')
}

/** El driveId de la biblioteca se resuelve una vez y se reutiliza */
let drivePromise = null

export function getDriveId() {
  drivePromise ??= (async () => {
    const site = await graphGet(
      `${GRAPH_BASE}/sites/${SHAREPOINT_HOSTNAME}:${SHAREPOINT_SITE_PATH}?$select=id`,
    )

    const drive = await graphGet(
      `${GRAPH_BASE}/sites/${site.id}/drive?$select=id`,
    )

    return drive.id
  })().catch((error) => {
    // Si falla, que el siguiente intento lo vuelva a resolver
    drivePromise = null
    throw error
  })

  return drivePromise
}

const ITEM_FIELDS =
  'id,name,size,webUrl,lastModifiedDateTime,createdDateTime,lastModifiedBy,file,folder'

/**
 * Archivos de una carpeta de canal, del más reciente al más antiguo.
 *
 * Las bases no están sueltas en la carpeta del canal: cuelgan de
 * `Gestión <Mes>-<Año> / <dd-MM-yyyy> /`. Recorrer ese árbol carpeta por
 * carpeta serían cientos de llamadas, así que se usa search, que baja todos
 * los descendientes en una sola (más las páginas que haga falta).
 */
export async function listFolderFiles(drivePath) {
  const driveId = await getDriveId()

  const items = await graphGetAll(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}:/search(q='')` +
      `?$select=${ITEM_FIELDS}&$top=200`,
  )

  return items
    .filter((item) => item.file)
    .sort(
      (a, b) =>
        new Date(b.lastModifiedDateTime) - new Date(a.lastModifiedDateTime),
    )
}

/** Hasta este tamaño se sube de un solo PUT; más arriba, por sesión */
const SUBIDA_DIRECTA_MAX = 4 * 1024 * 1024

/** Trozo de cada envío de una sesión de subida: múltiplo de 320 KiB */
const TROZO = 5 * 320 * 1024

/**
 * Sube un archivo a la misma carpeta donde vive otro.
 *
 * Es lo que hace falta para los lotes: se dividen a partir de una base que ya
 * está en SharePoint y tienen que quedar junto a ella, en la carpeta del día.
 *
 * Si ya hay un archivo con ese nombre la subida falla en vez de reemplazarlo:
 * pisar una base que la operación ya envió sería peor que el error.
 */
export async function uploadBesideItem(itemId, name, buffer) {
  const driveId = await getDriveId()

  const item = await graphGet(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}?$select=id,name,parentReference`,
  )

  const parentId = item.parentReference?.id

  if (!parentId) {
    throw new Error('No se pudo ubicar la carpeta del archivo original.')
  }

  const target =
    `${GRAPH_BASE}/drives/${driveId}/items/${parentId}:/${encodeURIComponent(name)}:`

  if (buffer.length <= SUBIDA_DIRECTA_MAX) {
    return graphSend(
      `${target}/content?@microsoft.graph.conflictBehavior=fail`,
      { method: 'PUT', body: buffer },
    )
  }

  // Archivos grandes: Graph obliga a subirlos por trozos
  const session = await graphSend(`${target}/createUploadSession`, {
    method: 'POST',
    contentType: 'application/json',
    body: JSON.stringify({
      item: { '@microsoft.graph.conflictBehavior': 'fail' },
    }),
  })

  let subido = null

  for (let start = 0; start < buffer.length; start += TROZO) {
    const end = Math.min(start + TROZO, buffer.length)

    const response = await fetch(session.uploadUrl, {
      method: 'PUT',
      headers: {
        'Content-Length': String(end - start),
        'Content-Range': `bytes ${start}-${end - 1}/${buffer.length}`,
      },
      body: buffer.subarray(start, end),
    })

    if (!response.ok) {
      const detail = await response.json().catch(() => null)
      const error = new Error(
        subirMensaje(response.status, detail?.error?.message),
      )
      error.status = response.status

      throw error
    }

    // El último trozo devuelve el archivo ya creado
    if (end === buffer.length) subido = await response.json()
  }

  return subido
}

/**
 * Descarga el contenido de un archivo.
 *
 * Se usa el endpoint /content, que responde con un redirect a una URL de
 * descarga; fetch lo sigue solo. Desde el navegador eso daría problemas de
 * CORS, pero acá corremos en el servidor y no aplica.
 */
export async function downloadFile(itemId) {
  const driveId = await getDriveId()

  const item = await graphGet(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}?$select=id,name,file`,
  )

  const token = await getToken()

  const response = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}/content`,
    { headers: { Authorization: `Bearer ${token}` } },
  )

  if (!response.ok) {
    const error = new Error(
      `No se pudo descargar el archivo (${response.status}).`,
    )
    error.status = response.status

    throw error
  }

  return {
    name: item.name,
    mimeType: item.file?.mimeType ?? 'application/octet-stream',
    buffer: Buffer.from(await response.arrayBuffer()),
  }
}
