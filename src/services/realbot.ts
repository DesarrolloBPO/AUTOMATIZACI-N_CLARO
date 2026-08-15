import type { SendRecord } from '../data/sends'

/**
 * Envíos masivos de WhatsApp leídos de RealBot, a través de la API local.
 *
 * De aquí sale la hora real en que salió cada base, en vez de la hora en que
 * alguien marcó la casilla en esta app.
 */
/**
 * De dónde salió la hora del envío.
 *
 * - `finished`: la del último mensaje, vista en vivo mientras el envío corría.
 *   Es exacta al segundo, y solo la hay si la app estaba abierta.
 * - `export`: la del último mensaje reconstruida del export de conversaciones
 *   de RealBot. Sirve para envíos ya pasados, pero solo llega al minuto.
 * - `created`: la de arranque, cuando ninguna de las dos se pudo resolver.
 */
export type TimeSource = 'finished' | 'export' | 'created'

export interface BulkSend {
  jobId: string
  status: string
  /** Plantilla usada, p. ej. recu_template_2 */
  template: string
  channelName: string
  /** Destinatarios de la base */
  total: number
  sent: number
  successCount: number
  errorCount: number
  failureReason: string | null
  /**
   * Si ya salió el último mensaje: el 129/129. Mientras no, las cantidades
   * son parciales y el envío no se puede llevar al seguimiento.
   */
  finished: boolean
  /** Cuando arrancó el envío */
  createdAt: string
  /** Cuando salió el último mensaje; null si no se vio terminar */
  finishedAt: string | null
  /** La hora buena ya elegida: la del último mensaje, o la de arranque */
  sentAt: string
  timeSource: TimeSource
  /** Fecha y hora ya convertidas a la zona de la operación */
  date: string
  time: string
}

/** Un destinatario al que no se le pudo enviar */
export interface BulkSendError {
  /** Número, como lo devuelve WhatsApp: 573043578437 */
  to: string
  /** Motivo tal cual, p. ej. "(#131000) Something went wrong" */
  error: string
}

/** Detalle de un envío, con los destinatarios que fallaron uno por uno */
export interface BulkSendDetail {
  jobId: string
  status: string
  total: number
  sent: number
  successCount: number
  errorCount: number
  failureReason: string | null
  finished: boolean
  /** Los tres solo vienen si se pidió el detalle con la fecha del envío */
  finishedAt: string | null
  sentAt: string | null
  timeSource: TimeSource | null
  errorRows: BulkSendError[]
}

/**
 * La API local quedó vieja. Se distingue del resto de errores porque en este
 * caso no se debe marcar nada: los datos que llegan no alcanzan para saber
 * cuántos mensajes salieron bien.
 */
export class RealbotOutdatedError extends Error {}

async function realbotJson<T>(path: string): Promise<T> {
  const response = await fetch(path)

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    throw new Error(body?.error ?? `RealBot respondió ${response.status}.`)
  }

  return (await response.json()) as T
}

/** Envíos masivos de un día. Sin fecha devuelve los más recientes */
export async function fetchBulkSends(date?: string): Promise<BulkSend[]> {
  const query = date ? `?date=${encodeURIComponent(date)}` : ''

  const data = await realbotJson<{ sends: BulkSend[] }>(
    `/api/realbot/bulk-sends${query}`,
  )

  // La API local se recarga solo al reiniciarla: Vite refresca el navegador,
  // pero el proceso de node se queda con el código viejo. Sin estos campos el
  // cruce no encontraría nada y el envío quedaría marcado con las filas del
  // archivo (129) en vez de con las que salieron bien (128), que es
  // justamente el error que esto evita.
  if (data.sends.length > 0 && data.sends[0].finished === undefined) {
    throw new RealbotOutdatedError(
      'La API local está corriendo una versión vieja: párala y vuelve a ' +
        'levantarla con npm run dev.',
    )
  }

  return data.sends
}

/**
 * Detalle de un envío: hace falta para saber qué números no salieron.
 *
 * Con la fecha viene además la hora del último mensaje, que se reconstruye
 * mirando los otros envíos de ese día.
 */
export function fetchBulkSendDetail(
  jobId: string,
  date?: string,
): Promise<BulkSendDetail> {
  const query = date ? `?date=${encodeURIComponent(date)}` : ''

  return realbotJson<BulkSendDetail>(
    `/api/realbot/bulk-sends/${encodeURIComponent(jobId)}${query}`,
  )
}

/** Los envíos de un día, del primero al último */
function sameDayInOrder(send: SendRecord, bulkSends: BulkSend[]) {
  return bulkSends
    .filter((item) => item.date === send.date)
    .sort((a, b) => a.createdAt.localeCompare(b.createdAt))
}

/**
 * El envío que le toca a un lote por su número.
 *
 * Los lotes de una base salen en orden —el lote 1 primero, el lote 2
 * después—, así que el lote 4 es el cuarto envío del día. Es lo único que
 * distingue lotes con la misma cantidad de filas: el 13/08 hubo ocho envíos de
 * 129, y solo el cuarto tuvo un mensaje con error.
 *
 * Para no marcar mal, la correspondencia se acepta únicamente si el día cuadra
 * completo: tantos envíos en RealBot como lotes en SharePoint, y el envío de
 * esa posición con los mismos destinatarios que filas tiene el archivo. Si algo
 * no cuadra —una base resubida, dos bases partidas el mismo día— se devuelve
 * null y se cae al cruce por cantidad, que pregunta antes de marcar.
 */
function matchByBatch(
  send: SendRecord,
  quantity: number | null,
  bulkSends: BulkSend[],
  usedJobIds: ReadonlySet<string>,
  batchesThatDay: number | null,
): BulkSend | null {
  if (!send.batch || quantity === null || !batchesThatDay) return null

  const ordered = sameDayInOrder(send, bulkSends)

  // Un envío de más o de menos rompe el conteo: mejor preguntar
  if (ordered.length !== batchesThatDay) return null

  const job = ordered[send.batch - 1]

  if (!job || !job.finished) return null

  // La comprobación que confirma que la posición era la correcta
  if (job.total !== quantity) return null

  return usedJobIds.has(job.jobId) ? null : job
}

/**
 * Qué envíos de RealBot podrían corresponder a un archivo de SharePoint.
 *
 * RealBot no guarda el nombre del archivo ni el de la campaña —solo la
 * plantilla y el canal—, así que el amarre se hace por fecha, por número de
 * lote y por cantidad.
 *
 * Primero manda el lote, que es exacto cuando el día cuadra. Si no se puede
 * usar, queda el cruce por cantidad: un archivo de 129 filas del 13/08 va con
 * el envío de ese día que salió a 129 destinatarios. Ese cruce no siempre
 * desempata, y por eso esto devuelve candidatos y no una respuesta única.
 *
 * `usedJobIds` son los envíos ya asignados a otro archivo. Descartarlos es lo
 * que permite resolver el caso de dos bases iguales el mismo día: la primera
 * toma un envío y a la segunda le queda solo el otro.
 *
 * Los envíos a medias quedan fuera: en un 80/129 todavía no se sabe ni la hora
 * del último mensaje ni cuántos van a fallar, así que marcarlo ahí dejaría el
 * seguimiento con una cantidad corta.
 */
export function matchBulkSends(
  send: SendRecord,
  quantity: number | null,
  bulkSends: BulkSend[],
  usedJobIds: ReadonlySet<string> = new Set(),
  /** Cuántos lotes de ese canal hay ese día en SharePoint */
  batchesThatDay: number | null = null,
): BulkSend[] {
  const byBatch = matchByBatch(
    send,
    quantity,
    bulkSends,
    usedJobIds,
    batchesThatDay,
  )

  if (byBatch) return [byBatch]

  const sameDay = bulkSends.filter(
    (item) =>
      item.finished && item.date === send.date && !usedJobIds.has(item.jobId),
  )

  if (quantity === null) return sameDay

  // La base tiene 129 filas y el envío salió a 129 destinatarios, hayan
  // fallado algunos o no: el cruce va contra `total`, no contra los que
  // salieron bien
  const exact = sameDay.filter((item) => item.total === quantity)

  // Sin coincidencia exacta se ofrecen todos los del día: puede que el archivo
  // traiga filas de más (encabezados repetidos, duplicados que RealBot quitó)
  return exact.length > 0 ? exact : sameDay
}

/** Si algún envío del día sigue corriendo, el día todavía no está cerrado */
export function unfinishedThatDay(
  send: SendRecord,
  bulkSends: BulkSend[],
): BulkSend | null {
  return sameDayInOrder(send, bulkSends).find((item) => !item.finished) ?? null
}
