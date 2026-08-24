import { request as httpsRequest } from 'node:https'
import { gunzipSync, gzipSync } from 'node:zlib'

/**
 * Cliente del API de OCM, el marcador de la operación.
 *
 * De aquí salen las **cargas**: cada base que se subió al marcador, con sus
 * registros ya gestionados. Es lo que antes se bajaba a mano del panel para
 * después subirlo en Tipificaciones; ahora se lee directo.
 *
 * Va en el servidor y no en el navegador por lo mismo que RealBot: las
 * credenciales no pueden quedar expuestas, y el API vive en otro origen y otro
 * puerto (`…ocmsoft.net:8462`), que no habilita CORS para esta aplicación.
 *
 * ## El protocolo, que tiene dos caras
 *
 * Todo cuelga de `/OCMAPI/DEV`, pero se pide de dos maneras distintas:
 *
 * 1. **Las listas del panel** son REST de toda la vida: un GET a
 *    `/OCMAPI/DEV/conn/…` con `skip` y `take`, que responde el JSON
 *    `{ data, totalCount }` sin comprimir. Así se leen las cargas.
 * 2. **Lo demás** va por POST a una ruta con nombre —`/Loads/GetDataByLoad`—
 *    con el cuerpo comprimido: el gzip de un JSON, con
 *    `Content-Type: text/plain`. La respuesta viene igual, gzip de un JSON.
 *
 * Hasta agosto de 2026 no había rutas con nombre: todo era un único POST a
 * `/OCMAPI/DEV/Select` con una consulta cifrada que se copiaba del panel. Ese
 * endpoint ya no existe —responde «404 - File Does Not Exists»— y las consultas
 * copiadas se fueron con él.
 *
 * El AES que usa el panel es solo para guardar cosas en el `localStorage` del
 * navegador; el API no lo usa.
 *
 * ## Por qué no se usa `fetch`
 *
 * El servidor de OCM busca las cabeceras **respetando mayúsculas**: quiere
 * `Authorization` y `Content-Type` tal cual. Con `authorization` en minúscula
 * hace como si no viniera y responde 401 «No valid key».
 *
 * El estándar HTTP dice que los nombres de cabecera no distinguen mayúsculas, y
 * por eso `fetch` las pasa todas a minúscula sin manera de evitarlo. Por eso
 * aquí se usa `node:https`, que las manda tal como se escriban. Chrome y curl
 * funcionan por lo mismo: las dos las mandan capitalizadas.
 *
 * Con el panel (`login.php`, `auth.php`) no pasa: eso es PHP y no le importa.
 *
 * ## Cómo se autentica
 *
 * OCM no ofrece llaves de servicio: lo único que entiende su API es el JWT de
 * sesión del panel, que dura unas cinco horas **y se invalida cada vez que la
 * sesión se renueva**. Un token copiado a mano puede morir en minutos, y el API
 * responde «No valid key» aunque su `exp` esté a horas.
 *
 * Por eso lo normal aquí es darle al servidor un usuario y una contraseña
 * (`OCM_USER` / `OCM_PASSWORD`): entra solo al panel, pide un token fresco y lo
 * vuelve a pedir cuando hace falta. Nadie tiene que copiar nada.
 *
 * ```
 * POST /ocmadmin/login.php   (user, password)   → cookie de sesión
 * GET  /ocmadmin/auth.php    (con esa cookie)   → { bearer_token }
 * ```
 *
 * `OCM_TOKEN` sigue funcionando como salida de emergencia, para cuando no se
 * quieran guardar credenciales; pero hay que estar copiándolo.
 */

const API_BASE = process.env.OCM_API_URL ?? 'https://winbpoglobal.ocmsoft.net:8462'

/**
 * El panel, que es lo que da los tokens.
 *
 * Comparte host y puerto con el API —antes el panel iba por el puerto normal—,
 * pero cuelga de /ocmadmin y no de /OCMAPI, así que sigue siendo una base
 * aparte y no un sufijo de API_BASE.
 */
const PANEL_URL =
  process.env.OCM_PANEL_URL ?? 'https://winbpoglobal.ocmsoft.net:8462/ocmadmin'

const USER = process.env.OCM_USER
const PASSWORD = process.env.OCM_PASSWORD

/** Token copiado a mano. Solo se usa si no hay usuario y contraseña */
const STATIC_TOKEN = process.env.OCM_TOKEN?.trim()

/** Si hay con qué autenticarse: credenciales, o un token copiado a mano */
export function checkOcmConfig() {
  if (USER && PASSWORD) return []
  if (STATIC_TOKEN) return []

  return ['OCM_USER', 'OCM_PASSWORD']
}

/** Lo que trae un JWT de OCM: de ahí salen el usuario y el vencimiento */
function claimsOf(token) {
  try {
    return JSON.parse(
      Buffer.from(token.split('.')[1], 'base64').toString('utf8'),
    )
  } catch {
    return {}
  }
}

/* ------------------------------------------------------------------ *
 * Sesión: el servidor entra al panel y se saca sus propios tokens
 * ------------------------------------------------------------------ */

/** Cookies de la sesión del panel, como las manda el navegador */
let cookies = null

/** El token vigente y cuándo deja de servir */
let session = { token: null, expiresAt: 0 }

/** Se pide uno nuevo un minuto antes de que venza, para no usarlo justo al filo */
const RENEW_MARGIN_MS = 60_000

/** Junta las cookies de una respuesta con las que ya se tenían */
function keepCookies(response) {
  const incoming = response.headers.getSetCookie?.() ?? []

  if (incoming.length === 0) return

  const jar = new Map(
    (cookies ?? '')
      .split('; ')
      .filter(Boolean)
      .map((cookie) => {
        const cut = cookie.indexOf('=')

        return [cookie.slice(0, cut), cookie.slice(cut + 1)]
      }),
  )

  for (const raw of incoming) {
    const [pair] = raw.split(';')
    const cut = pair.indexOf('=')

    jar.set(pair.slice(0, cut).trim(), pair.slice(cut + 1))
  }

  cookies = [...jar].map(([name, value]) => `${name}=${value}`).join('; ')
}

/**
 * Entra al panel con el usuario de la aplicación.
 *
 * Primero se pide la página de login: PHP abre ahí la sesión y manda su cookie,
 * y el envío del formulario es lo que la marca como autenticada. Sin esa
 * primera visita el POST llegaría sin sesión que autenticar.
 */
async function login() {
  cookies = null
  session = { token: null, expiresAt: 0 }

  keepCookies(await fetch(`${PANEL_URL}/login.php`))

  const response = await fetch(`${PANEL_URL}/login.php`, {
    method: 'POST',
    headers: {
      'content-type': 'application/x-www-form-urlencoded',
      ...(cookies ? { cookie: cookies } : {}),
    },
    body: new URLSearchParams({ user: USER, password: PASSWORD }),
    redirect: 'manual',
  })

  keepCookies(response)
}

/**
 * Un token fresco del panel.
 *
 * `auth.php` es lo que el propio panel llama al arrancar: con la cookie de la
 * sesión devuelve el JWT con el que se consulta el API.
 */
async function fetchToken() {
  const response = await fetch(`${PANEL_URL}/auth.php`, {
    headers: cookies ? { cookie: cookies } : {},
  })

  keepCookies(response)

  const body = await response.json().catch(() => null)

  return body?.bearer_token ?? null
}

/**
 * El token con el que se va a consultar, sacándolo si hace falta.
 *
 * Con credenciales se entra al panel y se pide uno nuevo cuando el que hay está
 * por vencer. Sin ellas queda el copiado a mano, que es lo que había antes.
 */
async function currentToken() {
  if (!USER || !PASSWORD) {
    if (STATIC_TOKEN) return STATIC_TOKEN

    const error = new Error(
      'Faltan OCM_USER y OCM_PASSWORD en el .env: sin ellos el servidor no ' +
        'puede entrar a OCM a leer las cargas.',
    )
    error.status = 503

    throw error
  }

  if (session.token && Date.now() < session.expiresAt - RENEW_MARGIN_MS) {
    return session.token
  }

  // Con la sesión viva alcanza con pedir otro token; si ya no lo está, se entra
  let token = cookies ? await fetchToken() : null

  if (!token) {
    await login()
    token = await fetchToken()
  }

  if (!token) {
    const error = new Error(
      'OCM no dejó entrar con OCM_USER y OCM_PASSWORD. Revisa que sean los ' +
        'mismos con los que abres el panel.',
    )
    error.status = 401

    throw error
  }

  const { exp } = claimsOf(token)

  session = { token, expiresAt: exp ? exp * 1000 : Date.now() + 60 * 60_000 }

  return token
}

/**
 * Por qué OCM rechazó el token.
 *
 * `«No valid key»` es el mensaje que da OCM ante cualquier 401 —incluso si la
 * petición va sin ninguna credencial—, así que no dice nada por sí solo. Lo
 * que sí distingue es el vencimiento, que se ve en el propio token.
 */
function rejectedTokenError(token, detail) {
  const { exp } = claimsOf(token)

  const motivo =
    exp && exp * 1000 < Date.now()
      ? 'El token de OCM venció (dura unas cinco horas).'
      : `OCM rechazó el token${detail ? ` («${detail}»)` : ''}.`

  const error = new Error(
    USER && PASSWORD
      ? motivo
      : `${motivo} Los tokens copiados a mano duran poco: ponle al servidor ` +
        'OCM_USER y OCM_PASSWORD en el .env y él se saca los suyos.',
  )
  error.status = 401

  return error
}

/**
 * Un POST al API.
 *
 * Va por `node:https` y no por `fetch` porque el servidor de OCM distingue
 * mayúsculas en los nombres de las cabeceras, y `fetch` las pasa todas a
 * minúscula. Con `authorization` en minúscula responde 401.
 */
function apiPost(path, token, body) {
  const url = new URL(`${API_BASE}${path}`)

  return new Promise((resolve, reject) => {
    const request = httpsRequest(
      {
        host: url.hostname,
        port: url.port || 443,
        path: url.pathname,
        method: 'POST',
        // Una conexión nueva por petición: Node reutiliza la anterior por
        // defecto y este servidor la corta a la segunda («socket hang up»),
        // que es justo lo que pasa al paginar una carga grande
        agent: false,
        headers: {
          // Las mayúsculas de estas dos no son un capricho de estilo: sin
          // ellas OCM no ve la credencial. Ver el comentario de arriba.
          Authorization: `Bearer ${token}`,
          'Content-Type': 'text/plain',
          'Content-Length': body.length,
        },
      },
      (response) => {
        const chunks = []

        response.on('data', (chunk) => chunks.push(chunk))
        response.on('end', () =>
          resolve({ status: response.statusCode, body: Buffer.concat(chunks) }),
        )
      },
    )

    request.on('error', reject)
    request.end(body)
  })
}

/**
 * Caracteres de control sueltos, que el JSON no admite dentro de una cadena.
 *
 * Los datos de la operación los traen —saltos de línea dentro de las notas del
 * asesor— y sin quitarlos el JSON.parse se cae. El panel de OCM hace lo mismo
 * antes de leer la respuesta.
 */
// eslint-disable-next-line no-control-regex -- justamente son los que hay que quitar
const CONTROL_CHARS = new RegExp('[\\u0000-\\u001F\\u007F]', 'g')

/**
 * Un POST a una ruta con nombre del API, por ejemplo `/Loads/GetDataByLoad`.
 *
 * `payload` es el objeto que la ruta espera; va comprimido, que es como lo
 * manda el panel.
 */
async function ocmPost(path, payload, reintento = false) {
  const token = await currentToken()

  // El API espera text/plain aunque lo que va sea el gzip de un JSON
  const response = await apiPost(
    `/OCMAPI/DEV${path}`,
    token,
    gzipSync(Buffer.from(JSON.stringify(payload))),
  )

  const raw = response.body

  // Viene gzip salvo cuando el API contesta un error suelto
  const isGzip = raw[0] === 0x1f && raw[1] === 0x8b
  const text = (isGzip ? gunzipSync(raw) : raw).toString('utf8')

  if (response.status === 401) {
    // Con credenciales se entra otra vez y se reintenta: es exactamente el caso
    // que esto viene a resolver, que el token se muera antes de tiempo
    if (USER && PASSWORD && !reintento) {
      cookies = null
      session = { token: null, expiresAt: 0 }

      return ocmPost(path, payload, true)
    }

    let detail = null

    try {
      detail = JSON.parse(text)?.description ?? null
    } catch {
      // El cuerpo no era JSON: se avisa igual, sin el motivo
    }

    throw rejectedTokenError(token, detail)
  }

  if (response.status < 200 || response.status >= 300) {
    const error = new Error(`OCM respondió ${response.status}`)
    error.status = response.status

    throw error
  }

  let data

  try {
    data = JSON.parse(text.replace(CONTROL_CHARS, ''))
  } catch {
    const error = new Error('OCM devolvió algo que no se pudo leer.')
    error.status = 502

    throw error
  }

  if (data?.Error || data?.error) {
    const error = new Error(String(data.Error ?? data.error))
    error.status = 502

    throw error
  }

  return data
}

/**
 * Un GET a una de las listas del panel, bajo `/OCMAPI/DEV/conn`.
 *
 * Estas sí van por `fetch`: responden JSON sin comprimir y no les molesta que
 * la cabecera vaya en minúscula, que es lo que obliga a `node:https` en el
 * resto del cliente.
 */
async function ocmGet(path, reintento = false) {
  const token = await currentToken()

  const response = await fetch(`${API_BASE}/OCMAPI/DEV/conn${path}`, {
    headers: { Authorization: `Bearer ${token}` },
  })

  if (response.status === 401) {
    // Igual que en el POST: si el token se murió antes de tiempo, se entra otra
    // vez al panel y se reintenta una sola vez
    if (USER && PASSWORD && !reintento) {
      cookies = null
      session = { token: null, expiresAt: 0 }

      return ocmGet(path, true)
    }

    throw rejectedTokenError(token, null)
  }

  if (!response.ok) {
    const error = new Error(`OCM respondió ${response.status}`)
    error.status = response.status

    throw error
  }

  const body = await response.json().catch(() => null)

  if (body === null) {
    const error = new Error('OCM devolvió algo que no se pudo leer.')
    error.status = 502

    throw error
  }

  return body
}

/** Fecha yyyy-mm-dd de un `dateload`, que llega como 2026-08-15T00:00:00 */
function loadDate(value) {
  return String(value ?? '').slice(0, 10)
}

/**
 * Las cargas de OCM, de la más reciente a la más antigua.
 *
 * Cada una es una base que la operación subió al marcador, con el mismo nombre
 * que tiene en SharePoint: `Base_Recupero_Agentes_15-08-2026`.
 */
export async function listLoads() {
  // Sin `take` el API devuelve solo las primeras 100. Se piden todas de una:
  // son unas ochocientas y cada una es una fila corta
  const body = await ocmGet(`/data/loads?skip=0&take=${LOADS_TAKE}`)

  const rows = Array.isArray(body) ? body : body?.data

  return (Array.isArray(rows) ? rows : [])
    .map((row) => ({
      idload: row.idload,
      /** Hace falta para pedir los registros: la consulta lo lleva */
      skilldef: row.skilldef,
      code: row.loadcode,
      name: row.loaddesc,
      campaign: row.campaign,
      date: loadDate(row.dateload),
      /** 1 mientras el marcador la está trabajando */
      active: row.active,
    }))
    .sort((a, b) => b.idload - a.idload)
}

/**
 * Tope de cargas que se piden de una.
 *
 * Es el mismo número que usa el panel para las listas que no pagina: alto de
 * sobra —hoy hay unas ochocientas cargas— sin llegar a pedir «todas» sin límite.
 */
const LOADS_TAKE = 100000

/** Cuántos registros se piden por vuelta. El panel usa este mismo tamaño */
const PAGE_SIZE = 1000

/** Tope de vueltas, por si el API dejara de respetar el desplazamiento */
const MAX_PAGES = 500

/**
 * Todos los registros de una carga, ya gestionados.
 *
 * Traen las columnas de la base (`CVAON`, `SUSCRIPTOR`, `number1`…) y las que
 * pone el marcador, entre ellas `endresultdesc`, que es la tipificación con la
 * que quedó cerrado el registro.
 *
 * Se piden de a `PAGE_SIZE` porque el API no devuelve una carga entera de una
 * sola vez: es la misma paginación que hace el panel al exportar.
 */
export async function getLoadRecords(idload, skilldef) {
  const records = []

  for (let page = 0; page < MAX_PAGES; page += 1) {
    const desde = records.length

    const rows = await ocmPost('/Loads/GetDataByLoad', {
      skilldef,
      idload: Number(idload),
      limit: PAGE_SIZE,
      offset: desde,
    })

    if (!Array.isArray(rows) || rows.length === 0) break

    records.push(...rows)

    // La última página viene incompleta: ahí se acabó la carga
    if (rows.length < PAGE_SIZE) break
  }

  return records
}
