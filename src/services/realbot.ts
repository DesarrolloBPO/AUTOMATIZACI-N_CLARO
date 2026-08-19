import { PlatformNotConfiguredError } from './platformError'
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
 * - `platform`: la que reporta la plataforma y no hay que reconstruir. Es la de
 *   los SMS de Inalambria: la tanda sale de una, así que la hora del envío es
 *   la hora en que salió, sin aproximaciones.
 */
export type TimeSource = 'finished' | 'export' | 'created' | 'platform'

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
  /**
   * A qué números salió, si la plataforma los publica. Inalambria sí; RealBot
   * no, y por eso es opcional.
   */
  phones?: string[]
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

    const motivo = body?.error ?? `RealBot respondió ${response.status}.`

    // Sin token configurado no hay nada que consultar, y eso no es una falla
    if (response.status === 503) throw new PlatformNotConfiguredError(motivo)

    throw new Error(motivo)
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

/**
 * Qué tanto se parecen los números de un archivo a los de un envío, de 0 a 1.
 *
 * Se mide contra el conjunto más grande de los dos, no contra el del archivo.
 * Un envío de 741 números contiene enteros los 250 de una base más chica, así
 * que mirando solo el archivo daría 100% y se marcaría con la cantidad del
 * otro. Contra el mayor eso queda en 0,34 y el envío se descarta, que es lo
 * correcto: un envío al que le sobran 491 destinatarios no es el de este
 * archivo.
 */
export function phoneMatch(
  phones: Iterable<string>,
  sent: Iterable<string>,
): number {
  const archivo = new Set(phones)
  const envio = new Set(sent)

  if (archivo.size === 0 || envio.size === 0) return 0

  let comunes = 0

  for (const phone of envio) {
    if (archivo.has(phone)) comunes += 1
  }

  return comunes / Math.max(archivo.size, envio.size)
}

/** Por debajo de esto los números no son los del archivo: es otro envío */
export const MIN_PHONE_MATCH = 0.8

/**
 * Entre varios envíos candidatos, el que de verdad corresponde al archivo.
 *
 * Cruzar por cantidad —«la base tiene 250 filas y este envío fue de 250»— es
 * suficiente casi siempre, pero se cae justo cuando más duele: el día que salen
 * dos bases del mismo tamaño no hay forma de saber cuál es cuál, y el envio
 * queda esperando a que alguien elija a mano.
 *
 * Cuando la plataforma publica a qué números le salió cada envío —Inalambria
 * sí— la duda se resuelve sola: se comparan los celulares del archivo con los
 * del envío y gana el que los tenga.
 *
 * Se exige que el parecido sea alto **y** que le saque ventaja clara al
 * segundo: dos lotes del mismo día pueden compartir números repetidos, y ante
 * la duda es mejor no marcar que marcar el que no es.
 */
export async function pickByPhones(
  candidates: BulkSend[],
  phones: string[],
  fetchPhones: (jobId: string) => Promise<string[]>,
): Promise<BulkSend | null> {
  if (phones.length === 0 || candidates.length === 0) return null

  const buscados = new Set(phones)

  const puntajes: { job: BulkSend; parecido: number }[] = []

  for (const job of candidates) {
    const suyos = await fetchPhones(job.jobId).catch(() => null)

    if (!suyos || suyos.length === 0) continue

    puntajes.push({ job, parecido: phoneMatch(buscados, suyos) })
  }

  puntajes.sort((a, b) => b.parecido - a.parecido)

  const [mejor, segundo] = puntajes

  /** Tiene que despegarse del segundo, o la duda sigue en pie */
  const VENTAJA = 0.2

  if (!mejor || mejor.parecido < MIN_PHONE_MATCH) return null
  if (segundo && mejor.parecido - segundo.parecido < VENTAJA) return null

  return mejor.job
}

/**
 * El envío que de verdad corresponde a un archivo, o null si no se puede
 * afirmar cuál es.
 *
 * Que quede un solo candidato no alcanza para marcarlo. Cuando la cantidad no
 * cuadra, `matchBulkSends` devuelve **todos** los envíos del día —el archivo
 * pudo traer filas de más—, así que si ese día hubo un único envío, ese único
 * candidato es el que sale, sea de este archivo o de otro. Es lo que pasó el
 * 18/08: la base de Recuperaciones, de 250 filas, quedó marcada con el envío
 * de la de OUT, que salió a 741 números.
 *
 * Por eso solo se marca solo en dos casos:
 *
 * 1. **Los números lo confirman**: la plataforma dice a qué celulares salió
 *    cada envío —Inalambria sí— y son los del archivo. Manda sobre todo lo
 *    demás, incluso si la cantidad de otro envío cuadra mejor.
 * 2. **La cantidad cuadra exacta** y hay un único envío con ella, cuando la
 *    plataforma no publica los números: es el caso de RealBot.
 *
 * Si no se da ninguno de los dos se devuelve null y el archivo queda para
 * elegir a mano: preferimos no marcar a marcar mal.
 */
export async function resolveBulkSend({
  candidates,
  quantity,
  phones,
  fetchPhones,
}: {
  candidates: BulkSend[]
  /** Filas del archivo; null cuando no se pudieron contar */
  quantity: number | null
  /** Celulares del archivo, si se pudieron leer */
  phones: string[]
  /** Solo las plataformas que publican los destinatarios lo traen */
  fetchPhones?: (jobId: string) => Promise<string[]>
}): Promise<BulkSend | null> {
  if (candidates.length === 0) return null

  // Con números se decide con números, aunque la cantidad cuadre: en SMS salen
  // dos bases de 250 el mismo día y la cantidad no distingue cuál fue cuál
  if (fetchPhones && phones.length > 0) {
    return pickByPhones(candidates, phones, fetchPhones)
  }

  if (
    candidates.length === 1 &&
    quantity !== null &&
    candidates[0].total === quantity
  ) {
    return candidates[0]
  }

  return null
}

/**
 * Margen entre las filas del archivo y los destinatarios del envío.
 *
 * La plataforma descarta números por el camino: la base de recu del 18/08 tenía
 * 744 filas y el envío salió a 741. Eso es normal y no significa nada.
 */
const MARGEN_CANTIDAD = 0.1

/**
 * Si un envío puede ser el de un archivo, mirando solo la cantidad.
 *
 * No es para elegir envío —para eso están el lote y los números—, sino para
 * descartar los imposibles: un archivo de 250 filas marcado con un envío de
 * 741 destinatarios no es un descarte de la plataforma, es otro archivo.
 */
export function fitsByQuantity(rows: number, total: number): boolean {
  return Math.abs(total - rows) <= rows * MARGEN_CANTIDAD
}

/**
 * Si el detalle de un envío llegó completo.
 *
 * El panel de Inalambria a veces devuelve el listado de mensajes corto: el
 * envío dice 743 destinatarios y el detalle trae 714. Con un detalle así no se
 * puede afirmar nada de los que faltan —no se sabe si no salieron o si el panel
 * no los publicó—, así que en ese caso se prefiere lo que dice el resumen del
 * envío y no se inventan errores.
 *
 * RealBot no publica destinatarios: su detalle no trae `phones` y siempre
 * cuenta como completo, que es como funcionó desde el principio.
 */
export function isDetailComplete(
  job: BulkSend,
  detail: BulkSendDetail | null,
): boolean {
  if (!detail?.phones) return true

  return detail.phones.length >= job.total
}

/**
 * Los números del archivo que se quedaron sin mensaje.
 *
 * Inalambria no los reporta como fallidos y ahí está el problema: el envío del
 * 18/08 a las 12:43 dice «250 mensajes, 0 con error», pero el detalle solo trae
 * 226 destinatarios. Los 24 que faltan no salen por ningún lado, y son justo
 * los que la operación necesita ver para volver a mandarlos. No están al final
 * del archivo ni son filas mal escritas —esas ni siquiera pasan el filtro de
 * `readPhones`—: están repartidos por toda la base.
 *
 * Se sacan comparando lo que se mandó con lo que llegó a tener mensaje. Y solo
 * si las dos listas se parecen: si apenas se cruzan, lo que hay es un envío que
 * no era de este archivo, y devolver la base entera como error sería peor que
 * no decir nada.
 */
export function missingRecipients(
  phones: string[],
  sent: string[] | null | undefined,
): BulkSendError[] {
  if (!sent || sent.length === 0 || phones.length === 0) return []

  const salieron = new Set(sent)
  const delArchivo = [...new Set(phones)]

  const comunes = delArchivo.filter((phone) => salieron.has(phone))

  /** Por debajo de esto el envío no es de este archivo y no hay nada que decir */
  if (comunes.length < delArchivo.length / 2) return []

  return delArchivo
    .filter((phone) => !salieron.has(phone))
    .map((phone) => ({
      to: phone,
      // Es lo único que se puede afirmar: la plataforma no le generó mensaje.
      // El motivo no lo publica
      error: 'sin mensaje en la plataforma',
    }))
}

/** Si algún envío del día sigue corriendo, el día todavía no está cerrado */
export function unfinishedThatDay(
  send: SendRecord,
  bulkSends: BulkSend[],
): BulkSend | null {
  return sameDayInOrder(send, bulkSends).find((item) => !item.finished) ?? null
}
