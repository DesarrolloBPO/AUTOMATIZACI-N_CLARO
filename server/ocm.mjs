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
 * ## El protocolo, que no es el de siempre
 *
 * Todo va por un único POST a `/OCMAPI/DEV/Select`, y con tres rarezas:
 *
 * 1. **El cuerpo va comprimido**: es el gzip de `{"data":[consulta, …params]}`,
 *    con `Content-Type: text/plain`. La respuesta viene igual, gzip de un JSON.
 * 2. **La consulta es opaca**: `data[0]` es una cadena cifrada que el servidor
 *    de OCM sabe traducir a la consulta que toca. El panel las trae dentro de
 *    su código, así que aquí van copiadas tal cual (ver QUERIES). No se pueden
 *    inventar ni modificar: son constantes.
 * 3. **El resto de `data` son los parámetros** de esa consulta, en orden.
 *
 * En agosto de 2026 OCM se llevó esto a rutas con nombre —un GET a
 * `/OCMAPI/DEV/conn/data/loads` y un POST a `/Loads/GetDataByLoad`— y el
 * cliente se reescribió para seguirlas. **En agosto de 2026 dio marcha atrás**:
 * esas rutas volvieron a responder 404 y el panel volvió a llamar a `/Select`,
 * así que aquí se restauró el protocolo de antes. Si vuelve a cambiar, se ve en
 * el tráfico del panel, en Data → Load Manager.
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
 * Va por el puerto normal. En agosto de 2026 se había mudado al 8462, el mismo
 * del API, y desde entonces volvió: hoy `…ocmsoft.net:8462/ocmadmin` responde
 * 404 y `…ocmsoft.net/ocmadmin` responde bien. Por eso es una base aparte y no
 * un sufijo de API_BASE: ya no comparten ni puerto.
 */
const PANEL_URL =
  process.env.OCM_PANEL_URL ?? 'https://winbpoglobal.ocmsoft.net/ocmadmin'

const USER = process.env.OCM_USER
const PASSWORD = process.env.OCM_PASSWORD

/** Token copiado a mano. Solo se usa si no hay usuario y contraseña */
const STATIC_TOKEN = process.env.OCM_TOKEN?.trim()

/**
 * Consultas del panel de OCM, copiadas de su código tal cual.
 *
 * Son cadenas cifradas por OCM: el servidor las reconoce y ejecuta la consulta
 * que representan. Si OCM cambia su panel puede que haya que volver a copiarlas
 * (salen del bundle de `winbpoglobal.ocmsoft.net/ocmadmin`, en la pantalla
 * Data → Load Manager).
 */
const QUERIES = {
  /** Todas las cargas. Parámetros: [usuario] */
  loads:
    'FKUZQ9MoHUcDKUJQBDYdBxo3ljNnJS2SBd4qo7yXfvZo3m1zHe0AEemy2fhxcXBh4qYLGT9w4f10wu5hXPU6LM3mSc8yy' +
    'HmxCmQQXgvfhRViBittNr8jtqiBt8qQrIfn5+i1BF1S1WPSUJfLJarmgT9SrjmUhs7qKmWiFR/B4z1OB29ltWkAdd9Uye' +
    'JpAXuzbhMYCIlR74LbD8IMdFlFK+V7ARSga1gwFHpxsH9SWHM=',

  /** Registros de una carga. Parámetros: [skilldef, idload, cuántos, desde] */
  loadRecords:
    'alSo/tgjYuupok4wx7VojsvvT0/xlVMF0FFVOO45PWjfkdbUSmCKq3lBWkZS0GcrG5rxYn/9w7WtDqQViEw4DBle9i3SK' +
    'POA2LuO+6tPHYCODksjFAw+qwfOxy6v1CCoeUFaRlLQZysbmvFif/3DtWHif9FHYxxAGV72LdIo84DYu477q08dgI4OSy' +
    'MUDD6rxxNXDq16wUt5QVpGUtBnKxua8WJ//cO1o23Qja87guwZXvYt0ijzgNi7jvurTx2ApATqUZoaHZAafLE0zQrC71V' +
    'iLrNthfIVuBA5uzfFSeLcvLyabEqOoNMVg7Guv/ashlcd+jhMaze+JWTRSZ5+wDahFY/eT4BWfX0+zSlHcH1Nm/tmDW2E' +
    'WoTedW79TcuXZ9GinnbvJQaZMLUZh/PdNjkeZz0SEmPcBKmhsgzlEIiD1VA6ZpUgbWj8sv5yow6l8mnQB3bjnyGONsNvc' +
    'ToupMs3FYqagTJGj/bIvSecquYfLlkY7Qepj52lBVkmws5vy+9PT/GVUwUhPtimBm5rJfyWta3TM3+++PyGhAQg5n2Bfv' +
    'L7AGGIb6cJB1zIRayfTk5QqX00tR+KkzetStmXXRle9i3SKPOA2LuO+6tPHYDqkCXswFLBOArN4tKEcse8eUFaRlLQZyu' +
    'CHFE3fnfBX9Zmxz44bpNBFMieeyHwDwj+K7zg4N/yNh+jR2+43P8i8O+rorHwTWeU3SCq+Psc7nlBWkZS0GcrghxRN353' +
    'wV+XoMJbTitkmH7GpoKz7XHoJ1ChMy8+UVDcvLyabEqOoBMg5EUA844XBKhkAhfQD6oPe74t5TMVFKcij3LOD1cULcgzW' +
    'hUJGZ5w7futPdLxgydQoTMvPlFQ3Ly8mmxKjqBZjS2iRzuL4fbbxPsnzgG7GV72LdIo84DYu477q08dgBb8+6lSkMUtL6' +
    'crhJa030KZMLUZh/PdNjkeZz0SEmPcyVRDKRnBtXMrwYoGvEqBa/oH3eQNBlD1IqmzmT+GdDKzUGbu0bey6ydQoTMvPlF' +
    'Q3Ly8mmxKjqDlfOcofAGIvX1Cu+p50zqxavdORlsDSYoGEDWyhvd2zoBeKKAbCXAsZ4Q0C7OFjAM=',
}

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

/** El usuario con el que se consulta, que va dentro del propio token */
function ocmUser(token) {
  return String(claimsOf(token).user ?? '')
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
 * Una llamada al API, con su cuerpo comprimido y su respuesta ya leída.
 *
 * `cuerpo` es una función del token porque los parámetros pueden llevarlo
 * dentro —el usuario sale del propio JWT— y el token puede cambiar entre el
 * primer intento y el reintento.
 *
 * Va aparte de `ocmSelect` porque no todo entra por `/Select`: la lista de
 * campañas de la pantalla de informes tiene su propia ruta y comparte todo lo
 * demás —la sesión, el gzip y el reintento cuando el token se muere—.
 */
export async function ocmRequest(path, cuerpo, reintento = false) {
  const token = await currentToken()

  // El API espera text/plain aunque lo que va sea el gzip de un JSON
  const response = await apiPost(
    path,
    token,
    gzipSync(Buffer.from(JSON.stringify(cuerpo(token)))),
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

      return ocmRequest(path, cuerpo, true)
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
 * Una consulta al API. `query` es una de las constantes de QUERIES —o una de
 * las de `informes-ocm.mjs`, que son del mismo tipo: cadenas que el servidor de
 * OCM sabe traducir a la consulta que representan.
 */
export async function ocmSelect(query, params = () => []) {
  return ocmRequest('/OCMAPI/DEV/Select', (token) => ({
    data: [query, ...params(token)],
  }))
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
  // El usuario va dentro del token, y el token puede cambiar entre reintentos:
  // por eso los parámetros se arman con el que se termine usando
  const rows = await ocmSelect(QUERIES.loads, (token) => [ocmUser(token)])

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

    const rows = await ocmSelect(QUERIES.loadRecords, () => [
      skilldef,
      Number(idload),
      PAGE_SIZE,
      desde,
    ])

    if (!Array.isArray(rows) || rows.length === 0) break

    records.push(...rows)

    // La última página viene incompleta: ahí se acabó la carga
    if (rows.length < PAGE_SIZE) break
  }

  return records
}
