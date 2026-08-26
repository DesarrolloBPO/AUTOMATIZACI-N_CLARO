/**
 * Cliente de Inalambria, la plataforma por la que salen los SMS.
 *
 * Es para SMS lo que RealBot es para WhatsApp: de aquí sale la hora real en
 * que salió cada base, en vez de la hora en que alguien marcó la casilla.
 *
 * ## Por qué no se usa la API key
 *
 * Inalambria publica un API con llaves propias (`sk_live_…`) y tiene un
 * endpoint que se llama, promisoriamente, `/v1/messages/history`. No sirve:
 * **solo lista los envíos hechos POR una API key**, y los de la operación se
 * hacen desde el panel. Con cualquier llave, en cualquier cuenta, responde
 * `200 { consumptions: [], total: 0 }`.
 *
 * No es una suposición: cada envío del panel trae `ApiKeyConsumption: []`, y el
 * propio panel lo advierte —«los consumos de API están disponibles en el
 * detalle de cada API key»—. Se perdió un buen rato creyendo que era la llave,
 * la cuenta o los permisos; queda escrito aquí para que nadie lo repita.
 * `npm run check:sms` sigue existiendo, pero solo para diagnosticar la llave.
 *
 * ## De dónde sale entonces
 *
 * Del mismo sitio del que lo saca el panel: su propio backend tRPC.
 *
 * ```
 * GET https://app.inalambria.express/api/trpc/consumption.get
 *     ?batch=1&input={"0":{"json":{"limit":50,"page":1}}}
 *
 * → data[]: { id, createdAt, nMessages, isSent, isCancelled, type,
 *             scheduledAt, amount, queueState,
 *             deliverySummary: { delivered, failed, cancelled,
 *                                pending, other, traced, total } }
 * ```
 *
 * Trae más que el API público: `deliverySummary` reparte los mensajes del
 * envío entre entregados, fallidos, cancelados y pendientes, así que el
 * seguimiento queda con los que de verdad salieron.
 *
 * Es un endpoint interno, no documentado: si Inalambria lo cambia, hay que
 * ajustarlo aquí. Es el precio de no depender de que soporte abra el oficial.
 *
 * ## Cómo entra
 *
 * Igual que OCM: con usuario y contraseña del panel, y el servidor se encarga.
 * La sesión es de Supabase, así que se pide un token con la contraseña y se
 * renueva sola con el `refresh_token` antes de vencer. Nadie copia nada a mano.
 */

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const PANEL_URL =
  process.env.INALAMBRIA_PANEL_URL ?? 'https://app.inalambria.express'

const SUPABASE_URL =
  process.env.INALAMBRIA_SUPABASE_URL ??
  'https://hvepsrgknahkpfnearxf.supabase.co'

/** La llave pública del cliente: es la que manda el navegador de cualquiera */
const SUPABASE_KEY = process.env.INALAMBRIA_SUPABASE_KEY

/**
 * La sesión del panel, copiada del navegador.
 *
 * El panel **no tiene** inicio de sesión con correo y contraseña —solo passkey
 * y cuentas de Google, Microsoft o Facebook—, así que el servidor no puede
 * entrar solo como hace con OCM: Supabase responde «Email logins are disabled».
 * Lo único que queda es que alguien copie su sesión una vez, como con RealBot.
 *
 * Se acepta tal cual venga: el valor de la cookie `sb-…-auth-token` (que va en
 * base64), el JSON de la sesión, o el `refresh_token` pelado. De cualquiera de
 * los tres se saca lo único que importa, que es el refresh token.
 *
 * A diferencia del de RealBot, este no vence a los pocos días: mientras el
 * servidor lo use, se renueva solo y no hay que volver a copiarlo.
 */
const SESSION = process.env.INALAMBRIA_SESSION

/** Las fechas del seguimiento son locales; el panel responde en UTC */
const TIMEZONE = process.env.INALAMBRIA_TIMEZONE ?? 'America/Bogota'

export function checkInalambriaConfig() {
  const faltan = []

  if (!SESSION) faltan.push('INALAMBRIA_SESSION')
  if (!SUPABASE_KEY) faltan.push('INALAMBRIA_SUPABASE_KEY')

  return faltan
}

function noConfigurado() {
  const error = new Error(
    'Falta la sesión del panel de Inalambria en el .env (' +
      checkInalambriaConfig().join(', ') +
      '): sin ella no se puede leer el historial de SMS.',
  )
  error.status = 503

  return error
}

/* ------------------------------------------------------------------ sesión */

/**
 * El refresh token, venga como venga.
 *
 * Copiar la cookie entera es más fácil que ir a buscar un campo adentro, así
 * que se acepta cualquiera de las formas en que puede quedar en el portapapeles.
 */
function refreshTokenDe(valor) {
  const crudo = String(valor ?? '').trim()

  if (!crudo) return null

  let json = crudo

  // @supabase/ssr guarda la sesión en base64 con este prefijo
  if (crudo.startsWith('base64-')) {
    json = Buffer.from(crudo.slice('base64-'.length), 'base64url').toString(
      'utf8',
    )
  } else if (crudo.includes('%')) {
    try {
      json = decodeURIComponent(crudo)
    } catch {
      json = crudo
    }
  }

  try {
    const dato = JSON.parse(json)

    // La forma vieja es la pareja [access_token, refresh_token]
    if (Array.isArray(dato)) return dato[1] ?? null

    return dato.refresh_token ?? dato.currentSession?.refresh_token ?? null
  } catch {
    // No es JSON: entonces ya es el refresh token pelado
    return crudo
  }
}

/**
 * Supabase cambia el refresh token cada vez que se usa, así que hay que guardar
 * el nuevo: si no, al reiniciar el servidor el del `.env` ya no sirve y tocaría
 * volver a copiar la sesión. Es un dato de esta máquina, no del repositorio.
 */
const SESSION_FILE = process.env.INALAMBRIA_STATE_FILE
  ? process.env.INALAMBRIA_STATE_FILE
  : fileURLToPath(new URL('./.inalambria-session.json', import.meta.url))

function leerGuardado() {
  try {
    return JSON.parse(readFileSync(SESSION_FILE, 'utf8')).refresh_token ?? null
  } catch {
    // Todavía no hay archivo, o quedó corrupto: se usa el del .env
    return null
  }
}

function guardar(refreshToken) {
  try {
    mkdirSync(dirname(SESSION_FILE), { recursive: true })
    writeFileSync(
      SESSION_FILE,
      JSON.stringify({ refresh_token: refreshToken }, null, 2),
    )
  } catch (error) {
    console.error(
      `[inalambria] no se pudo guardar la sesión: ${error.message}`,
    )
  }
}

/** La sesión viva, tal como la devuelve Supabase */
let sesion = null

/** Una sola renovación a la vez, aunque lleguen tres consultas juntas */
let entrando = null

/** Se renueva un minuto antes de vencer: un token justo puede llegar tarde */
const MARGEN_MS = 60_000

async function pedirToken(refreshToken) {
  const response = await fetch(
    `${SUPABASE_URL}/auth/v1/token?grant_type=refresh_token`,
    {
      method: 'POST',
      headers: {
        apikey: SUPABASE_KEY,
        authorization: `Bearer ${SUPABASE_KEY}`,
        'content-type': 'application/json',
      },
      body: JSON.stringify({ refresh_token: refreshToken }),
    },
  )

  const body = await response.json().catch(() => null)

  if (!response.ok) {
    const error = new Error(
      body?.error_description ??
        body?.msg ??
        `Supabase respondió ${response.status}`,
    )
    // Una credencial mala no es un problema pasajero, es configuración: se
    // marca como 503 para que la app degrade a marcado manual en vez de
    // gritar un error. Supabase usa 400 y 422 para eso
    error.status =
      response.status === 400 || response.status === 422 ? 503 : response.status

    throw error
  }

  return body
}

/**
 * La sesión del panel, renovando solo cuando hace falta.
 *
 * Se prueba primero el token guardado —que es el último que sirvió— y si ya no
 * vale se cae al del `.env`. Así un `.env` recién actualizado a mano gana sobre
 * un guardado que quedó viejo, y un reinicio no obliga a copiar nada.
 */
async function getSesion() {
  if (!SESSION || !SUPABASE_KEY) throw noConfigurado()

  const vigente =
    sesion && Number(sesion.expires_at ?? 0) * 1000 - MARGEN_MS > Date.now()

  if (vigente) return sesion

  entrando ??= (async () => {
    try {
      const candidatos = [...new Set([leerGuardado(), refreshTokenDe(SESSION)])]

      let ultimo = null

      for (const token of candidatos.filter(Boolean)) {
        try {
          sesion = await pedirToken(token)

          if (sesion.refresh_token) guardar(sesion.refresh_token)

          return sesion
        } catch (error) {
          ultimo = error
        }
      }

      sesion = null

      const error = new Error(
        'Inalambria no aceptó la sesión del panel' +
          (ultimo ? `: ${ultimo.message}` : '') +
          '. Hay que volver a copiar INALAMBRIA_SESSION del navegador.',
      )
      error.status = ultimo?.status ?? 503

      throw error
    } finally {
      entrando = null
    }
  })()

  return entrando
}

/* -------------------------------------------------------------- el llamado */

/** El identificador del proyecto de Supabase, que nombra la cookie */
const PROJECT_REF = new URL(SUPABASE_URL).hostname.split('.')[0]

const COOKIE = `sb-${PROJECT_REF}-auth-token`

/** Tope por cookie de @supabase/ssr: más largo que esto va partido en trozos */
const TROZO = 3180

function cookieDeSesion(actual) {
  const valor = `base64-${Buffer.from(JSON.stringify(actual)).toString(
    'base64url',
  )}`

  if (valor.length <= TROZO) return `${COOKIE}=${valor}`

  const trozos = []

  for (let i = 0; i * TROZO < valor.length; i += 1) {
    trozos.push(`${COOKIE}.${i}=${valor.slice(i * TROZO, (i + 1) * TROZO)}`)
  }

  return trozos.join('; ')
}

/**
 * Las tres formas en que el panel puede aceptar la sesión.
 *
 * No están documentadas y dependen de la versión de la librería que use
 * Inalambria, así que en vez de adivinar se prueban en orden y se recuerda la
 * que funcionó. La primera que devuelva datos se queda para el resto de la
 * corrida; si un día deja de servir, se vuelve a probar desde el principio.
 */
const ESTRATEGIAS = [
  {
    nombre: 'cookie',
    cabeceras: (actual) => ({ cookie: cookieDeSesion(actual) }),
  },
  {
    nombre: 'authorization',
    cabeceras: (actual) => ({ authorization: `Bearer ${actual.access_token}` }),
  },
  {
    nombre: 'cookie-pareja',
    cabeceras: (actual) => ({
      cookie: `${COOKIE}=${encodeURIComponent(
        JSON.stringify([actual.access_token, actual.refresh_token]),
      )}`,
    }),
  },
]

/** La que sirvió la última vez: se prueba primero */
let estrategia = null

/** Un procedimiento tRPC, con la sesión ya resuelta */
async function trpc(procedimiento, entrada) {
  const actual = await getSesion()

  const input = encodeURIComponent(JSON.stringify({ 0: { json: entrada } }))
  const url = `${PANEL_URL}/api/trpc/${procedimiento}?batch=1&input=${input}`

  const intentos = estrategia
    ? [estrategia, ...ESTRATEGIAS.filter((e) => e !== estrategia)]
    : ESTRATEGIAS

  let ultimo = null

  for (const intento of intentos) {
    const response = await fetch(url, {
      headers: {
        accept: 'application/json',
        'content-type': 'application/json',
        ...intento.cabeceras(actual),
      },
    })

    const body = await response.json().catch(() => null)
    // tRPC contesta 200 aunque falle: el error va dentro del cuerpo
    const fallo = body?.[0]?.error?.data ?? null

    if (response.ok && !fallo) {
      estrategia = intento

      return body?.[0]?.result?.data?.json ?? null
    }

    ultimo = fallo ?? { httpStatus: response.status, code: body?.message }

    // Un rechazo de sesión es lo único que vale la pena reintentar de otra
    // forma; cualquier otro error va a fallar igual con las tres
    if (ultimo.httpStatus !== 401 && ultimo.httpStatus !== 403) break
  }

  estrategia = null

  const error = new Error(
    `Inalambria rechazó la sesión del panel (${
      ultimo?.code ?? ultimo?.httpStatus ?? 'sin detalle'
    }). Revisa INALAMBRIA_USER y INALAMBRIA_PASSWORD.`,
  )
  error.status = ultimo?.httpStatus === 403 ? 403 : 401

  throw error
}

/* -------------------------------------------------------------- los envíos */

/** Fecha local yyyy-mm-dd de un instante ISO, en la zona de la operación */
function localDate(iso) {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: TIMEZONE,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(new Date(iso))
}

/** Hora local HH:mm:ss, que es como la guarda el seguimiento */
function localTime(iso) {
  return new Intl.DateTimeFormat('en-GB', {
    timeZone: TIMEZONE,
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false,
  }).format(new Date(iso))
}

/**
 * Si el envío ya salió.
 *
 * Un programado que todavía no llega a su hora, uno en curso o uno cancelado
 * no se puede llevar al seguimiento: su hora no es definitiva.
 */
export function isSent(row) {
  return row.isSent === true && row.isCancelled !== true
}

/**
 * Deja cada envío con la fecha y la hora ya resueltas a la zona local, y con
 * los mismos nombres que usan los envíos de RealBot.
 *
 * Que las dos plataformas devuelvan la misma forma es lo que permite que el
 * panel las cruce con el mismo código: al final un envío es una fecha, una
 * hora y una cantidad de destinatarios.
 *
 * **La hora es la de arranque del envío**, que en SMS es la buena: la tanda
 * sale de una y el panel no publica la hora de cada mensaje. En los programados
 * la buena es `scheduledAt`, que es cuando de verdad salió, no cuando alguien
 * dejó el envío listo.
 */
function toSmsSend(row) {
  const scheduled = row.type === 'SCHEDULED' && row.scheduledAt
  const stamp = scheduled ? row.scheduledAt : row.createdAt

  const total = Number(row.nMessages ?? 0)
  const sent = isSent(row)

  const resumen = row.deliverySummary ?? null

  /**
   * Los que salieron: los entregados **más los pendientes**.
   *
   * Un pendiente no es un mensaje que falló, es uno que salió y del que el
   * operador todavía no reportó la entrega. Y no aparece por ningún lado: el
   * envío de 250 del 25/08 traía `delivered: 246, pending: 4` y su detalle
   * devolvía 246 destinatarios, así que al seguimiento iban 246 de una base de
   * 250 —menos de lo que muestra el propio panel—. Contarlos con los
   * entregados es lo que deja el archivo cuadrado con la base que salió.
   *
   * Los fallidos y los cancelados sí quedan fuera: esos no salieron.
   *
   * Cuando todavía no hay resumen se asume que salió completo, que es lo que
   * muestra la pantalla.
   */
  const entregados = resumen
    ? Number(resumen.delivered ?? 0) + Number(resumen.pending ?? 0)
    : sent
      ? total
      : 0

  const fallidos = Number(resumen?.failed ?? 0)

  return {
    jobId: String(row.id),
    status: row.isCancelled ? 'cancelled' : sent ? 'sent' : 'pending',
    /** El panel no guarda el nombre de la campaña: lo más parecido es el texto */
    template: row.sampleMessage ?? '',
    channelName: 'SMS',
    total,
    sent: entregados,
    successCount: entregados,
    errorCount: fallidos,
    failureReason: null,
    finished: sent,
    createdAt: row.createdAt,
    /** Solo para los programados: es la hora a la que quedó de salir */
    scheduledAt: row.scheduledAt ?? null,
    finishedAt: null,
    sentAt: stamp,
    /** La reporta la plataforma; no es una aproximación como en RealBot */
    timeSource: 'platform',
    date: localDate(stamp),
    time: localTime(stamp),
    /** Lo que costó el envío, que es lo que muestra el panel */
    amount: row.amount ?? null,
  }
}

/* --------------------------------------------------- los destinatarios */

/**
 * A quién le llegó cada mensaje de un envío.
 *
 * ```
 * GET /api/trpc/consumption.getMessages
 *     ?input={"0":{"json":{"consumptionId":"…","limit":100,"page":1}}}
 *
 * → data[]: { id, receivedAt, results: [{ to, status, errorName,
 *                                        acceptedAt, statusAt }] }
 * ```
 *
 * Esto es lo que permite saber **qué archivo** salió en ese envío: los números
 * de la base de SharePoint se comparan con los `to` de aquí. Cruzar por
 * cantidad —«la base tiene 250 filas y el envío fue de 250»— falla el día que
 * salen dos bases del mismo tamaño; cruzar por números no falla nunca.
 *
 * Los mensajes vienen agrupados: cada `data[]` es una tanda con varios
 * destinatarios adentro, así que hay que aplanar `results`.
 */
async function listMessages(consumptionId) {
  /**
   * Por id de mensaje, no en una lista suelta: así una página repetida no
   * duplica destinatarios y se puede saber si una vuelta trajo algo nuevo.
   */
  const mensajes = new Map()

  for (let page = 1; page <= MAX_PAGES; page += 1) {
    const body = await trpc('consumption.getMessages', {
      consumptionId,
      limit: PAGE_MESSAGES,
      page,
    })

    const rows = body?.data ?? []

    if (rows.length === 0) break

    const antes = mensajes.size

    for (const row of rows) mensajes.set(row.id, row)

    // Una vuelta que no trae nada nuevo es que el panel dejó de paginar: si no
    // se corta aquí, un `page` que el API ignore da vueltas hasta el tope
    if (mensajes.size === antes) break

    /**
     * Una página corta **no** significa que se acabó.
     *
     * Antes se paraba ahí, y el panel devuelve páginas cortas en medio del
     * listado: el envío de OUT del 18/08 se quedaba en 226 destinatarios de
     * los 250 que el propio panel dice que salieron, y los 24 que faltaban
     * parecían no haber salido. Ahora solo se para cuando una vuelta viene
     * vacía, cuando no trae nada nuevo o cuando ya se juntó el total que el
     * panel reporta.
     */
    const total = Number(body?.pagination?.total ?? 0)

    if (total && mensajes.size >= total) break
  }

  const recipients = []

  // Los mensajes vienen agrupados: cada uno es una tanda con varios
  // destinatarios adentro, así que hay que aplanar `results`
  for (const row of mensajes.values()) {
    for (const result of row.results ?? []) {
      recipients.push({
        to: result.to,
        status: result.status,
        errorName: result.errorName,
        /** Cuando el operador lo recibió: la hora buena del mensaje */
        acceptedAt: result.acceptedAt ?? row.receivedAt ?? null,
        statusAt: result.statusAt ?? null,
      })
    }
  }

  return recipients
}

/** Solo los dígitos, sin el 57 del país: así los compara la app */
export function normalizePhone(value) {
  const digits = String(value ?? '').replace(/\D/g, '')

  return digits.length > 10 && digits.startsWith('57')
    ? digits.slice(-10)
    : digits
}

/** Un mensaje cuenta como entregado mientras no se sepa que falló */
function entregado(recipient) {
  return recipient.status !== 'failed' && recipient.status !== 'rejected'
}

/**
 * El detalle de un envío, con la misma forma que el de RealBot.
 *
 * Trae dos cosas que el resumen no tiene: los números a los que salió —para
 * saber qué archivo fue— y la hora del último mensaje, que es más precisa que
 * la de arranque de la tanda.
 */
export async function getSmsSendDetail(jobId) {
  const recipients = await listMessages(jobId)

  const fallidos = recipients.filter((item) => !entregado(item))

  // La hora del último que salió: la tanda arranca de una pero los mensajes se
  // van entregando, y lo que interesa es cuándo terminó de salir la base
  const horas = recipients
    .map((item) => item.acceptedAt)
    .filter(Boolean)
    .sort()

  const ultima = horas.at(-1) ?? null

  return {
    jobId: String(jobId),
    status: fallidos.length === recipients.length ? 'failed' : 'sent',
    total: recipients.length,
    sent: recipients.length - fallidos.length,
    successCount: recipients.length - fallidos.length,
    errorCount: fallidos.length,
    failureReason: null,
    finished: true,
    finishedAt: ultima,
    sentAt: ultima,
    timeSource: ultima ? 'platform' : null,
    /**
     * El motivo va en `error`, con el mismo nombre que en RealBot: es la
     * clave que lee la pantalla (`BulkSendError`), y con cualquier otra el
     * globo de la cantidad mostraba «573… — undefined».
     */
    errorRows: fallidos.map((item) => ({
      to: normalizePhone(item.to),
      error: item.errorName ?? item.status ?? 'sin detalle',
    })),
    /** Los números a los que salió, para cruzarlos con el archivo */
    phones: recipients.map((item) => normalizePhone(item.to)),
  }
}

/** Lo que pide el panel es 20; 50 baja las vueltas sin pedir de más */
const PAGE_SIZE = 50

/** Mensajes por vuelta al pedir el detalle de un envío */
const PAGE_MESSAGES = 100

/** Tope de páginas, por si el panel ignorara el número de página */
const MAX_PAGES = 20

/**
 * Envíos de SMS, del más reciente al más antiguo.
 *
 * `consumption.get` no filtra por fecha —el panel tampoco lo hace—, así que
 * cuando se pide un día se va pidiendo página por página hasta pasarse de esa
 * fecha. Como vienen del más nuevo al más viejo, marcar un archivo de hoy
 * cuesta una sola vuelta.
 */
export async function listSmsSends({ date } = {}) {
  const rows = []

  for (let page = 1; page <= MAX_PAGES; page += 1) {
    const body = await trpc('consumption.get', { limit: PAGE_SIZE, page })

    const pageRows = body?.data ?? []

    if (pageRows.length === 0) break

    rows.push(...pageRows)

    // Una página incompleta es la última
    if (pageRows.length < PAGE_SIZE) break

    // Sin fecha basta con la primera página: son los envíos recientes
    if (!date) break

    // Ya se pasó del día pedido: lo que sigue es más viejo todavía
    if (localDate(pageRows.at(-1).createdAt) < date) break
  }

  const sends = rows.map(toSmsSend)

  sends.sort((a, b) => b.createdAt.localeCompare(a.createdAt))

  return date ? sends.filter((send) => send.date === date) : sends
}
