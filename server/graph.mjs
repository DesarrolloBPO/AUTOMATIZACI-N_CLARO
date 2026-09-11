import { SHAREPOINT_HOSTNAME, SHAREPOINT_SITE_PATH } from './folders.mjs'

const GRAPH_BASE = process.env.GRAPH_BASE_URL ?? 'https://graph.microsoft.com/v1.0'

const TENANT_ID = process.env.AZURE_TENANT_ID
const CLIENT_ID = process.env.AZURE_CLIENT_ID
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET

/**
 * El registro con el que se ESCRIBE, que no es el mismo con el que se lee.
 *
 * Hicieron falta dos porque ninguno de los dos sirve para todo:
 *
 *   el de lectura   puede usar `search`, que es como se leen las carpetas de
 *                   canal —cuelgan de «Gestión Mes-Año/día», y recorrer ese
 *                   árbol carpeta por carpeta serían cientos de llamadas—,
 *                   pero al crear o subir algo responde 403.
 *
 *   el de escritura puede crear y subir, pero es de alcance acotado al sitio
 *                   (Sites.Selected) y con él `search` responde 500.
 *
 * Así que cada uno hace lo que sabe. Si no se configura el de escritura, se
 * escribe con el de lectura y las subidas fallan con 403, como antes de tener
 * este segundo registro.
 */
const WRITE_TENANT_ID = process.env.AZURE_WRITE_TENANT_ID || TENANT_ID
const WRITE_CLIENT_ID = process.env.AZURE_WRITE_CLIENT_ID || CLIENT_ID
const WRITE_CLIENT_SECRET =
  process.env.AZURE_WRITE_CLIENT_SECRET || CLIENT_SECRET

/** Si hay un registro aparte para escribir, o se escribe con el de lectura */
export function tieneCredencialesDeEscritura() {
  return Boolean(
    process.env.AZURE_WRITE_CLIENT_ID && process.env.AZURE_WRITE_CLIENT_SECRET,
  )
}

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

/** El de escritura se guarda aparte: es de otro registro y vence por su lado */
let cachedWrite = { token: null, expiresAt: 0 }

/**
 * Token de aplicación, el de leer o el de escribir.
 *
 * `escritura` decide con qué registro se pide. Los dos se guardan hasta poco
 * antes de vencer, cada uno en lo suyo.
 */
async function getToken(escritura = false) {
  const guardado = escritura ? cachedWrite : cached

  if (guardado.token && Date.now() < guardado.expiresAt) {
    return guardado.token
  }

  const tenant = escritura ? WRITE_TENANT_ID : TENANT_ID

  const response = await fetch(
    `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: escritura ? WRITE_CLIENT_ID : CLIENT_ID,
        client_secret: escritura ? WRITE_CLIENT_SECRET : CLIENT_SECRET,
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

    throw new Error(
      `No se pudo obtener el token de Azure${escritura ? ' de escritura' : ''}: ${detail}`,
    )
  }

  const nuevo = {
    token: data.access_token,
    // Un minuto de margen para no usar un token que expira en el camino
    expiresAt: Date.now() + (data.expires_in - 60) * 1000,
  }

  if (escritura) cachedWrite = nuevo
  else cached = nuevo

  return nuevo.token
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
  // Todo lo que cambia algo va con el registro de escritura
  const token = await getToken(true)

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
    return tieneCredencialesDeEscritura()
      ? 'SharePoint no deja escribir: el registro de escritura ' +
        '(AZURE_WRITE_CLIENT_ID) no tiene permiso sobre esta carpeta.'
      : 'SharePoint no deja escribir: la aplicación de Azure solo tiene ' +
        'permiso de lectura. Hay que darle credenciales de escritura en ' +
        'AZURE_WRITE_CLIENT_ID / AZURE_WRITE_CLIENT_SECRET, o concederle ' +
        'escritura sobre el sitio (Sites.Selected con rol «write»).'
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
 * Deja de un item solo los campos que pide `listFolderFiles`.
 *
 * El delta devuelve el driveItem entero: la ruta del padre, los eTag y una URL
 * de descarga firmada que ella sola pesa más que todo lo demás. Como lo que
 * trae el delta viaja hasta el navegador, se recorta para que se vea igual que
 * lo que devuelve una lectura normal y no cueste más de lo que vale.
 */
export function recortarItem(item) {
  const recorte = {}

  for (const campo of ITEM_FIELDS.split(',')) {
    if (item[campo] !== undefined) recorte[campo] = item[campo]
  }

  return recorte
}

/**
 * Cuántas carpetas de día se recorren de verdad en cada lectura.
 *
 * Cinco cubren un puente entero, así que aunque el índice de SharePoint se
 * atasque varios días seguidos no se pierde nada. Medido: subir de tres a
 * cinco casi no cuesta —el tiempo se va en abrir las carpetas de mes, no los
 * días—, y bajar de ahí solo estrecha el margen. Se mueve con `DIAS_RECIENTES`.
 */
const DIAS_RECIENTES = Number(process.env.DIAS_RECIENTES ?? 5)

/**
 * Cuántas carpetas de mes se abren para sacar esos días.
 *
 * Dos, no una: el primero de mes la carpeta del mes nuevo tiene un solo día y
 * los últimos del mes anterior quedarían fuera del recorrido.
 */
const MESES_RECIENTES = 2

/** De lo tocado más recientemente a lo más viejo */
function porFechaDesc(a, b) {
  return new Date(b.lastModifiedDateTime) - new Date(a.lastModifiedDateTime)
}

function listarHijos(driveId, itemId) {
  return graphGetAll(
    `${GRAPH_BASE}/drives/${driveId}/items/${itemId}/children` +
      `?$select=${ITEM_FIELDS}&$top=200`,
  )
}

/**
 * Los archivos de las carpetas de día más recientes, abiertas una por una.
 *
 * Esto es lo que ve lo que acaba de entrar. Ordena las carpetas por fecha de
 * modificación y no por nombre: si alguien sube una base a un día viejo, esa
 * carpeta salta al frente sola y también se recoge.
 */
async function listarRecientes(driveId, drivePath) {
  const raiz = await graphGet(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}?$select=id`,
  )

  const dentro = await listarHijos(driveId, raiz.id)

  // Base Plana no tiene Gestión ni días: los archivos cuelgan de la carpeta
  const sueltos = dentro.filter((item) => item.file)

  const meses = dentro
    .filter((item) => item.folder)
    .sort(porFechaDesc)
    .slice(0, MESES_RECIENTES)

  if (!meses.length) return sueltos

  const contenido = (
    await Promise.all(meses.map((mes) => listarHijos(driveId, mes.id)))
  ).flat()

  const dias = contenido
    .filter((item) => item.folder)
    .sort(porFechaDesc)
    .slice(0, DIAS_RECIENTES)

  const porDia = await Promise.all(
    dias.map((dia) => listarHijos(driveId, dia.id)),
  )

  return [
    ...sueltos,
    ...contenido.filter((item) => item.file),
    ...porDia.flat().filter((item) => item.file),
  ]
}

/**
 * Cuánto vale lo que devolvió el índice antes de volver a preguntarle.
 *
 * Las dos mitades de la lectura envejecen a ritmos muy distintos. El recorrido
 * de los últimos días es lo vivo y cuesta poco, así que se rehace cada vez. El
 * search cubre el histórico —cientos de bases de meses pasados que ya no se
 * tocan—, tarda nueve segundos y no tiene sentido repetirlo cada diez: sin
 * esto, la lectura entera pasaba de veinte segundos y el servidor se quedaba
 * releyendo sin parar.
 *
 * Lo que se borre en SharePoint puede tardar esto en desaparecer de la tabla.
 * No es una pérdida: el índice de búsqueda tarda lo suyo en enterarse igual.
 */
const BUSQUEDA_MS = Number(process.env.BUSQUEDA_CACHE_MS ?? 5 * 60_000)

/** Lo que devolvió el índice por carpeta, con la hora en que se pidió */
const busquedas = new Map()

async function buscarConCache(driveId, drivePath) {
  const entrada = busquedas.get(drivePath)

  if (entrada && Date.now() - entrada.at < BUSQUEDA_MS) return entrada.items

  const items = await graphGetAll(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}:/search(q='')` +
      `?$select=${ITEM_FIELDS}&$top=200`,
  )

  busquedas.set(drivePath, { at: Date.now(), items })

  return items
}

/**
 * Archivos de una carpeta de canal, del más reciente al más antiguo.
 *
 * Las bases no están sueltas en la carpeta del canal: cuelgan de
 * `Gestión <Mes>-<Año> / <dd-MM-yyyy> /`. Recorrer ese árbol entero son
 * cientos de llamadas y casi un minuto, así que el grueso se pide con search,
 * que baja todos los descendientes de una.
 *
 * Pero **search va por el índice de búsqueda de SharePoint, y ese índice tarda
 * minutos en enterarse de lo que acaba de entrar**: justo lo que Novedades
 * tiene que mostrar. Medido en esta biblioteca, se dejaba fuera los ocho
 * archivos que habían entrado esa mañana. Por eso encima del search se
 * recorren de verdad las carpetas de los últimos días, que es donde caen las
 * bases nuevas.
 *
 * Las dos lecturas van a la vez: es la misma carpeta mirada de dos maneras.
 */
export async function listFolderFiles(drivePath) {
  const driveId = await getDriveId()

  const [buscados, recientes] = await Promise.all([
    buscarConCache(driveId, drivePath),
    listarRecientes(driveId, drivePath).catch((cause) => {
      // Sin el recorrido la carpeta se sigue viendo, solo que lo de hoy puede
      // tardar en salir. Quedarse sin nada sería peor
      console.warn(
        `[graph] No se pudo recorrer «${drivePath}»: ${cause.message}`,
      )

      return []
    }),
  ])

  const porId = new Map()

  // Primero lo buscado y encima lo recorrido: si el índice devolvió una
  // versión vieja del archivo, manda la que se acaba de leer de la carpeta
  for (const item of buscados) if (item.file) porId.set(item.id, item)
  for (const item of recientes) if (item.file) porId.set(item.id, item)

  return [...porId.values()].sort(porFechaDesc)
}

/**
 * Punto de partida para vigilar la biblioteca: un token que dice «de aquí en
 * adelante».
 *
 * Con `token=latest` Graph no enumera la biblioteca entera —serían miles de
 * archivos y muchas páginas—, sino que devuelve de una el marcador desde el
 * cual se cuentan los cambios siguientes.
 */
export async function deltaInicial() {
  const driveId = await getDriveId()

  const page = await graphGet(
    `${GRAPH_BASE}/drives/${driveId}/root/delta?token=latest`,
  )

  return page['@odata.deltaLink']
}

/**
 * Lo que cambió en la biblioteca desde el token, y el token de la vuelta
 * siguiente.
 *
 * Casi siempre vuelve vacío y pesa unos cientos de bytes; eso es lo que
 * permite preguntar cada pocos segundos sin castigar la cuota de Graph, cosa
 * que releer las carpetas con `search` no aguantaría.
 *
 * Va **sin** `$select`: el delta trae el driveItem completo, y de ahí sale el
 * archivo que se le muestra a Novedades sin tener que releer nada.
 *
 * Si el token caducó, Graph responde 410 y hay que pedir uno nuevo. Eso lo
 * resuelve quien llama, que es el único que sabe qué hacer con la vuelta que
 * se pierde.
 */
export async function leerDelta(deltaLink) {
  const items = []

  let next = deltaLink
  let siguiente = null

  while (next) {
    const page = await graphGet(next)

    items.push(...page.value)

    next = page['@odata.nextLink']
    siguiente = page['@odata.deltaLink'] ?? siguiente
  }

  return { items, deltaLink: siguiente ?? deltaLink }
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

  return subirPorTrozos(session.uploadUrl, buffer)
}

/**
 * Envía el archivo por trozos a una sesión de subida ya abierta.
 *
 * Lo usan las dos formas de subir —junto a otro archivo y por ruta—, que solo
 * se diferencian en cómo se abre la sesión.
 */
async function subirPorTrozos(uploadUrl, buffer) {
  let subido = null

  for (let start = 0; start < buffer.length; start += TROZO) {
    const end = Math.min(start + TROZO, buffer.length)

    const response = await fetch(uploadUrl, {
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
 * Los hijos directos de una carpeta, por su ruta.
 *
 * `listFolderFiles` no sirve aquí: usa `search`, que baja por todo el árbol y
 * va por el índice de SharePoint —que tarda en enterarse—. El buzón necesita
 * lo contrario, exactamente lo que hay en esta carpeta y al instante, porque
 * de eso depende saber si el robot ya tomó su archivo.
 */
export async function listChildrenByPath(drivePath) {
  const driveId = await getDriveId()

  return graphGetAll(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}:` +
      `/children?$select=${ITEM_FIELDS}&$top=200`,
  )
}

/**
 * Crea una carpeta, o devuelve la que ya estaba.
 *
 * Es lo que deja armar el buzón sin pisar nada: se puede llamar mil veces y la
 * segunda en adelante no hace daño.
 */
export async function ensureFolder(parentPath, name) {
  const driveId = await getDriveId()

  const padre = parentPath
    ? `root:/${encodePath(parentPath)}:`
    : 'root'

  try {
    return await graphSend(`${GRAPH_BASE}/drives/${driveId}/${padre}/children`, {
      method: 'POST',
      contentType: 'application/json',
      body: JSON.stringify({
        name,
        folder: {},
        '@microsoft.graph.conflictBehavior': 'fail',
      }),
    })
  } catch (error) {
    if (error.status !== 409) throw error

    // Ya existía: se devuelve la que hay
    return graphGet(
      `${GRAPH_BASE}/drives/${driveId}/root:/` +
        `${encodePath(parentPath ? `${parentPath}/${name}` : name)}`,
    )
  }
}

/**
 * Sube un archivo a una carpeta de la biblioteca, por su ruta.
 *
 * Como en los lotes, si ya hay uno con ese nombre **falla** en vez de
 * reemplazarlo: dejar dos veces la misma parte no puede pisar lo que el robot
 * ya esté trabajando.
 */
export async function uploadToPath(folderPath, name, buffer) {
  const driveId = await getDriveId()

  const target =
    `${GRAPH_BASE}/drives/${driveId}/root:/` +
    `${encodePath(`${folderPath}/${name}`)}:`

  if (buffer.length <= SUBIDA_DIRECTA_MAX) {
    return graphSend(
      `${target}/content?@microsoft.graph.conflictBehavior=fail`,
      { method: 'PUT', body: buffer },
    )
  }

  const session = await graphSend(`${target}/createUploadSession`, {
    method: 'POST',
    contentType: 'application/json',
    body: JSON.stringify({
      item: { '@microsoft.graph.conflictBehavior': 'fail' },
    }),
  })

  return subirPorTrozos(session.uploadUrl, buffer)
}

/** Descarga un archivo de la biblioteca por su ruta */
export async function downloadByPath(drivePath) {
  const driveId = await getDriveId()
  const token = await getToken()

  const response = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}:/content`,
    { headers: { Authorization: `Bearer ${token}` } },
  )

  if (!response.ok) {
    const error = new Error(
      `No se pudo descargar «${drivePath}» (${response.status}).`,
    )
    error.status = response.status

    throw error
  }

  return Buffer.from(await response.arrayBuffer())
}

/** Borra un elemento por su ruta. Lo borrado va a la papelera del sitio */
export async function deleteByPath(drivePath) {
  const driveId = await getDriveId()

  // Borrar también cambia la biblioteca: va con el registro de escritura
  const token = await getToken(true)

  const response = await fetch(
    `${GRAPH_BASE}/drives/${driveId}/root:/${encodePath(drivePath)}`,
    { method: 'DELETE', headers: { Authorization: `Bearer ${token}` } },
  )

  if (!response.ok && response.status !== 404) {
    const error = new Error(`No se pudo borrar «${drivePath}» (${response.status}).`)
    error.status = response.status

    throw error
  }

  return true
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
