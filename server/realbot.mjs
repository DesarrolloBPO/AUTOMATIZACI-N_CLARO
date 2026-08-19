import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * Cliente del API de RealBot, de donde sale la hora real de los envíos de
 * WhatsApp. El panel (app.realbotia.com) consume este mismo endpoint en
 * Mensajería → Envío masivo → Historial.
 *
 * Va en el servidor y no en el navegador por dos razones: el token no puede
 * quedar expuesto, y `control.realbotia.com` no habilita CORS para otros
 * orígenes, así que desde el navegador la petición ni siquiera saldría.
 */

const API_BASE =
  process.env.REALBOT_API_URL ?? 'https://control.realbotia.com/api'

const TOKEN = process.env.REALBOT_TOKEN

/** Las fechas del seguimiento son locales; RealBot responde en UTC */
const TIMEZONE = process.env.REALBOT_TIMEZONE ?? 'America/Bogota'

export function checkRealbotConfig() {
  return TOKEN ? [] : ['REALBOT_TOKEN']
}

/**
 * El token es el JWT de sesión del panel y va en `authorization` **sin** el
 * prefijo `Bearer`: con `Bearer` la API responde 401.
 */
async function realbotGet(path, params = {}) {
  if (!TOKEN) {
    const error = new Error(
      'Falta REALBOT_TOKEN en el .env: sin él no se puede consultar RealBot.',
    )
    error.status = 503

    throw error
  }

  const url = new URL(`${API_BASE}${path}`)

  for (const [key, value] of Object.entries(params)) {
    if (value !== undefined && value !== null) {
      url.searchParams.set(key, String(value))
    }
  }

  const response = await fetch(url, {
    headers: {
      authorization: TOKEN,
      accept: 'application/json',
      'x-preferred-currency': 'COP',
    },
  })

  // Un token vencido no llega como 401 sino como 403 «El token ha expirado»,
  // que sin traducir no dice qué hacer: los dos son lo mismo, hay que copiar
  // otro del panel
  if (response.status === 401 || response.status === 403) {
    const error = new Error(
      `RealBot rechazó el token (${response.status}). Los tokens duran unos ` +
        'días: hay que volver a copiarlo del panel (consola de ' +
        "app.realbotia.com, `localStorage.getItem('pkt')`) y actualizar " +
        'REALBOT_TOKEN en el .env.',
    )
    error.status = response.status

    throw error
  }

  const body = await response.json().catch(() => null)

  if (!response.ok) {
    const error = new Error(
      body?.message ?? `RealBot respondió ${response.status}`,
    )
    error.status = response.status

    throw error
  }

  return body
}

/** Fecha local yyyy-mm-dd de un instante ISO, en la zona de la operación */
function localDate(iso) {
  // en-CA da directamente yyyy-mm-dd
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
 * Un envío terminó cuando RealBot lo da por cerrado o cuando ya salieron
 * todos los mensajes de la base: el 129/129 del panel.
 *
 * Todo lo demás —un envío a medias, en 80/129— cuenta como en curso. Mientras
 * lo esté, `successCount` y `errorCount` son parciales y no sirven para el
 * seguimiento: si se marcara ahí, la cantidad quedaría corta.
 */
export function isFinished(row) {
  if (row.status === 'completed' || row.status === 'failed') return true

  const total = Number(row.total)

  return total > 0 && Number(row.sent) >= total
}

/* ------------------------------------------------------------------ *
 * Hora del último mensaje
 *
 * RealBot no la publica: de cada envío solo da `createdAt`, que es cuando
 * arrancó, y el avance `sent`/`total`. Ni la fila del historial ni el
 * detalle del job traen `finishedAt`.
 *
 * Se saca de dos formas, de mejor a peor:
 *
 * 1. `finished` — mirando el envío mientras corre. El vigilante le pregunta
 *    cada pocos segundos y sella el instante en que llega al 129/129. Es
 *    exacto al segundo, pero solo funciona con el servidor prendido.
 *
 * 2. `export` — reconstruida del export de conversaciones, que trae una
 *    columna «Fecha Envío Plantilla» con la hora en que a cada contacto le
 *    salió la plantilla. El último mensaje del envío es la más tardía de
 *    las de su ventana. Sirve hacia atrás, para envíos que ya pasaron, pero
 *    el export solo da hora y minuto: la hora sale al minuto, sin segundos.
 *
 * Si ninguna se puede resolver queda `created`, la de arranque, y la app lo
 * marca como aproximado.
 * ------------------------------------------------------------------ */

/** Cada cuánto se revisa el historial en busca de envíos que arrancaron */
const POLL_MS = Number(process.env.REALBOT_POLL_MS ?? 15_000)

/** Cada cuánto se le pregunta a un envío que ya está en curso */
const TRACK_MS = Number(process.env.REALBOT_TRACK_MS ?? 2_000)

/** Cuántas filas del historial se miran en cada revisión */
const WATCH_LIMIT = 20

/** Un envío que en cuatro horas no terminó se da por perdido */
const MAX_WATCH_MS = Number(process.env.REALBOT_MAX_WATCH_MS ?? 4 * 60 * 60_000)

const STATE_FILE = process.env.REALBOT_STATE_FILE
  ? process.env.REALBOT_STATE_FILE
  : fileURLToPath(new URL('./.bulk-send-times.json', import.meta.url))

/** jobId → lo que se vio al terminar. Sobrevive a los reinicios del servidor */
let finishedTimes = readState()

function readState() {
  try {
    return JSON.parse(readFileSync(STATE_FILE, 'utf8'))
  } catch {
    // Todavía no hay archivo, o quedó corrupto: se empieza de cero
    return {}
  }
}

function writeState() {
  try {
    mkdirSync(dirname(STATE_FILE), { recursive: true })
    writeFileSync(STATE_FILE, JSON.stringify(finishedTimes, null, 2))
  } catch (error) {
    console.error(`[realbot] no se pudo guardar la hora de fin: ${error.message}`)
  }
}

/** Envíos que se están mirando ahora mismo: jobId → temporizador */
const watching = new Map()

/**
 * Le pregunta a un envío en curso cada pocos segundos hasta que llega al
 * total, y guarda ese instante como su hora de finalización.
 */
function watchUntilFinished(row) {
  const { jobId } = row

  if (watching.has(jobId) || finishedTimes[jobId]) return

  const since = Date.now()

  console.log(
    `[realbot] envío ${jobId} en curso (${row.sent}/${row.total}): ` +
      'esperando el último mensaje',
  )

  const stop = () => {
    clearInterval(timer)
    watching.delete(jobId)
  }

  const timer = setInterval(async () => {
    try {
      const detail = (await realbotGet(`/channel/bulk-send/${jobId}`))?.data

      if (!detail) return

      if (!isFinished(detail)) {
        if (Date.now() - since > MAX_WATCH_MS) {
          stop()

          console.error(
            `[realbot] el envío ${jobId} lleva demasiado sin terminar ` +
              `(${detail.sent}/${detail.total}): se deja de mirar`,
          )
        }

        return
      }

      stop()

      finishedTimes[jobId] = {
        finishedAt: new Date().toISOString(),
        total: detail.total,
        sent: detail.sent,
        successCount: detail.successCount,
        errorCount: detail.errorCount,
      }

      writeState()

      console.log(
        `[realbot] envío ${jobId} terminó en ${detail.sent}/${detail.total}: ` +
          `${detail.successCount} enviados, ${detail.errorCount} con error`,
      )
    } catch (error) {
      stop()

      console.error(
        `[realbot] se perdió el rastro del envío ${jobId}: ${error.message}`,
      )
    }
  }, TRACK_MS)

  // Un temporizador suelto no debe impedir que el proceso termine
  timer.unref?.()

  watching.set(jobId, timer)
}

/**
 * Revisa el historial y se queda mirando los envíos que estén en curso.
 *
 * Los que ya aparecen terminados en la primera mirada no se sellan: no se vio
 * cuándo salió su último mensaje, y poner la hora en que se los descubrió
 * sería inventarla.
 */
export function startBulkSendWatcher() {
  if (!TOKEN) {
    console.warn(
      '[realbot] sin REALBOT_TOKEN no se puede vigilar el fin de los envíos: ' +
        'la hora de WhatsApp va a ser la de arranque, no la del último mensaje.',
    )

    return
  }

  let quiet = false

  const tick = async () => {
    try {
      const body = await realbotGet('/channel/bulk-send', {
        limit: WATCH_LIMIT,
        offset: 0,
      })

      quiet = false

      for (const row of body?.data?.rows ?? []) {
        if (!isFinished(row)) watchUntilFinished(row)
      }
    } catch (error) {
      // Con el token vencido esto fallaría cada 15 s: se avisa una sola vez
      if (!quiet) {
        quiet = true

        console.error(`[realbot] no se pudo revisar el historial: ${error.message}`)
      }
    }
  }

  const timer = setInterval(tick, POLL_MS)
  timer.unref?.()

  void tick()

  console.log(
    `[realbot] vigilando envíos en curso cada ${POLL_MS / 1000} s ` +
      `(seguimiento fino cada ${TRACK_MS / 1000} s)`,
  )
}

/* ------------------------------------------------------------------ *
 * Reconstrucción de la hora desde el export de conversaciones
 * ------------------------------------------------------------------ */

/** Cuánto se guarda un export ya bajado, para no pedirlo en cada marcado */
const EXPORT_CACHE_MS = Number(process.env.REALBOT_EXPORT_CACHE_MS ?? 600_000)

/** `${channelId}|${date}` → { at, rows } */
const exportCache = new Map()

let channelsCache = null

/** Los canales de WhatsApp, para pasar del nombre del envío a su id */
async function channelIdsByName() {
  if (channelsCache && Date.now() - channelsCache.at < EXPORT_CACHE_MS) {
    return channelsCache.byName
  }

  const body = await realbotGet('/channel/basic/all')

  const byName = new Map((body?.data ?? []).map((item) => [item.name, item.id]))

  channelsCache = { at: Date.now(), byName }

  return byName
}

/** Desfase de la zona de la operación en ese instante, en ms */
function zoneOffset(timestamp) {
  const parts = Object.fromEntries(
    new Intl.DateTimeFormat('en-US', {
      timeZone: TIMEZONE,
      hour12: false,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    })
      .formatToParts(new Date(timestamp))
      .map((part) => [part.type, part.value]),
  )

  const asUtc = Date.UTC(
    Number(parts.year),
    Number(parts.month) - 1,
    Number(parts.day),
    Number(parts.hour) % 24,
    Number(parts.minute),
    Number(parts.second),
  )

  return asUtc - timestamp
}

/** «13/08/2026 11:40», que el export da en hora local, a instante */
function parseExportDate(text) {
  const match = String(text ?? '').match(
    /(\d{2})\/(\d{2})\/(\d{4})[ ,]+(\d{1,2}):(\d{2})/,
  )

  if (!match) return null

  const [, day, month, year, hour, minute] = match.map(Number)

  const guess = Date.UTC(year, month - 1, day, hour, minute)

  // Dos pasadas: la primera da un desfase aproximado, la segunda lo afina
  return guess - zoneOffset(guess - zoneOffset(guess))
}

/**
 * Del export de conversaciones de un canal y un día, cuándo le salió la
 * plantilla a cada contacto.
 *
 * Es una fila por conversación, no por mensaje: si a un contacto le llegaron
 * dos plantillas ese día solo queda la última. No importa para lo que se
 * busca —la hora más tardía de cada ventana—, pero explica que la cuenta de
 * filas de un envío no dé igual a sus destinatarios.
 */
async function templateTimes(channelId, date) {
  const key = `${channelId}|${date}`
  const cached = exportCache.get(key)

  if (cached && Date.now() - cached.at < EXPORT_CACHE_MS) return cached.rows

  const url = new URL(`${API_BASE}/chat/conversations/export`)

  url.searchParams.set('channelId', channelId)
  url.searchParams.set('dateFrom', date)
  url.searchParams.set('dateTo', date)
  url.searchParams.set('format', 'excel')

  const response = await fetch(url, {
    headers: { authorization: TOKEN, 'x-preferred-currency': 'COP' },
  })

  if (!response.ok) {
    throw new Error(`el export de conversaciones respondió ${response.status}`)
  }

  // SheetJS pesa bastante y solo hace falta aquí
  const { default: XLSX } = await import('xlsx')

  const book = XLSX.read(Buffer.from(await response.arrayBuffer()), {
    type: 'buffer',
  })

  const sheet = book.Sheets.Conversaciones

  const rows = (
    sheet ? XLSX.utils.sheet_to_json(sheet, { defval: null }) : []
  )
    .map((row) => ({
      template: row['Última Plantilla'],
      at: parseExportDate(row['Fecha Envío Plantilla']),
    }))
    .filter((row) => row.at && row.template)

  exportCache.set(key, { at: Date.now(), rows })

  return rows
}

/** El instante llevado al minuto, que es la resolución que da el export */
function toMinute(iso) {
  return Math.floor(Date.parse(iso) / 60_000) * 60_000
}

/**
 * Hora del último mensaje de cada envío de un día, sacada del export.
 *
 * Cada envío se queda con los mensajes de su plantilla que salieron entre su
 * arranque y el arranque del siguiente envío del mismo canal. Los dos
 * extremos van al minuto: el export no da segundos, así que un mensaje del
 * envío de las 11:38:33 aparece como 11:38 y, sin redondear el corte,
 * caería del lado del envío anterior.
 *
 * Devuelve un Map jobId → instante ISO. Los envíos sin mensajes en su ventana
 * no entran: mejor quedarse con la hora de arranque que inventar una.
 */
async function finishTimesFromExport(dayRows) {
  const byJob = new Map()

  const ordered = [...dayRows].sort((a, b) =>
    a.createdAt.localeCompare(b.createdAt),
  )

  const byName = await channelIdsByName()

  /** Un export por canal que haya enviado ese día */
  const rowsByChannel = new Map()

  for (const name of new Set(ordered.map((row) => row.channelName))) {
    const channelId = byName.get(name)

    if (!channelId) continue

    rowsByChannel.set(
      name,
      await templateTimes(channelId, localDate(ordered[0].createdAt)),
    )
  }

  ordered.forEach((row, index) => {
    const next = ordered
      .slice(index + 1)
      .find((item) => item.channelName === row.channelName)

    const from = toMinute(row.createdAt)
    const to = next ? toMinute(next.createdAt) : Infinity

    const mine = (rowsByChannel.get(row.channelName) ?? []).filter(
      (item) =>
        item.template === row.templateName && item.at >= from && item.at < to,
    )

    if (mine.length === 0) return

    byJob.set(
      row.jobId,
      new Date(Math.max(...mine.map((item) => item.at))).toISOString(),
    )
  })

  return byJob
}

/**
 * Deja cada envío con la fecha y la hora ya resueltas a la zona local.
 *
 * La hora es la del último mensaje —vista en vivo por el vigilante, o
 * reconstruida del export— y la de arranque cuando ninguna de las dos se
 * pudo resolver; `timeSource` dice cuál es. La fecha sale siempre del
 * arranque: es el día de la base, y es por lo que se cruza con el archivo de
 * SharePoint.
 */
function toBulkSend(row, exported = null) {
  // La del vigilante manda: es al segundo, la del export solo al minuto
  const watchedAt = finishedTimes[row.jobId]?.finishedAt ?? null

  const finishedAt = watchedAt ?? exported ?? null
  const stamp = finishedAt ?? row.createdAt

  return {
    jobId: row.jobId,
    status: row.status,
    template: row.templateName,
    channelName: row.channelName,
    /** Destinatarios de la base */
    total: row.total,
    /** Los que salieron, y de esos los que no dieron error */
    sent: row.sent,
    successCount: row.successCount,
    errorCount: row.errorCount,
    failureReason: row.failureReason,
    /** Un envío a medias no se puede llevar al seguimiento */
    finished: isFinished(row),
    createdAt: row.createdAt,
    /** Instante en que salió el último mensaje, si se pudo resolver */
    finishedAt,
    /** Hora que la app debe usar, ya elegida entre las tres */
    sentAt: stamp,
    timeSource: watchedAt ? 'finished' : exported ? 'export' : 'created',
    date: localDate(row.createdAt),
    time: localTime(stamp),
  }
}

const PAGE_SIZE = 50

/** Tope de páginas, por si el API ignora los parámetros de paginación */
const MAX_PAGES = 20

/**
 * Filas del historial tal como las da RealBot, de la más nueva a la más vieja.
 *
 * Con `date` se recorren páginas hasta pasarse de ese día y se devuelven solo
 * las de esa fecha: en el historial hay cientos y solo interesan las del día
 * del archivo que se está marcando.
 */
async function rawBulkSends({ date, limit = PAGE_SIZE } = {}) {
  const found = []

  for (let page = 0; page < MAX_PAGES; page += 1) {
    const body = await realbotGet('/channel/bulk-send', {
      limit,
      offset: page * limit,
    })

    const rows = body?.data?.rows ?? []

    if (rows.length === 0) break

    if (!date) {
      found.push(...rows)
    } else {
      found.push(...rows.filter((row) => localDate(row.createdAt) === date))

      // Vienen ordenados del más nuevo al más viejo: si la última fila de la
      // página ya es anterior al día buscado, no hace falta seguir
      if (localDate(rows.at(-1).createdAt) < date) break
    }

    const pagination = body?.data?.pagination

    if (pagination && (page + 1) * limit >= pagination.total) break

    // Si el API ignorara offset, la segunda página vendría igual que la
    // primera: se corta para no dar vueltas
    if (page > 0 && rows[0]?.jobId === found[0]?.jobId && !date) break
  }

  return found
}

/**
 * Las horas reconstruidas de un día, o un Map vacío si no se pudieron sacar.
 *
 * Que falle el export no puede tumbar el listado: sin él los envíos se quedan
 * con la hora de arranque, que es como estaban antes.
 */
async function exportedTimes(dayRows) {
  if (dayRows.length === 0) return new Map()

  try {
    return await finishTimesFromExport(dayRows)
  } catch (error) {
    console.error(
      `[realbot] no se pudo reconstruir la hora del último mensaje: ${error.message}`,
    )

    return new Map()
  }
}

/**
 * Envíos masivos, del más reciente al más antiguo.
 *
 * Solo con `date` se reconstruye la hora del último mensaje: sin fecha habría
 * que bajar el export de cada canal de cada día del historial.
 */
export async function listBulkSends({ date, limit = PAGE_SIZE } = {}) {
  const rows = await rawBulkSends({ date, limit })

  const exported = date ? await exportedTimes(rows) : new Map()

  return rows.map((row) => toBulkSend(row, exported.get(row.jobId) ?? null))
}

/**
 * Detalle de un envío, con `errorRows`: los destinatarios que no salieron,
 * cada uno con su número y el motivo que devolvió WhatsApp.
 *
 * Con `date` viene además la hora del último mensaje. Se pide aparte porque
 * para reconstruirla hacen falta los otros envíos del día: el de un envío
 * termina donde arranca el siguiente del mismo canal.
 */
export async function getBulkSend(jobId, date) {
  const detail = (await realbotGet(`/channel/bulk-send/${jobId}`))?.data

  if (!detail) {
    const error = new Error(`RealBot no devolvió el envío ${jobId}.`)
    error.status = 404

    throw error
  }

  let hora = { finishedAt: null, sentAt: null, timeSource: null }

  if (date) {
    const dayRows = await rawBulkSends({ date })
    const row = dayRows.find((item) => item.jobId === jobId)

    if (row) {
      const exported = await exportedTimes(dayRows)

      const { finishedAt, sentAt, timeSource } = toBulkSend(
        row,
        exported.get(jobId) ?? null,
      )

      hora = { finishedAt, sentAt, timeSource }
    }
  }

  return {
    jobId: detail.jobId,
    status: detail.status,
    total: detail.total,
    sent: detail.sent,
    successCount: detail.successCount,
    errorCount: detail.errorCount,
    failureReason: detail.failureReason,
    finished: isFinished(detail),
    ...hora,
    /** Uno por cada mensaje que no se pudo enviar */
    errorRows: (detail.errorRows ?? []).map((item) => ({
      to: item.to,
      error: item.error,
    })),
  }
}
