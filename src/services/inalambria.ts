import { PlatformNotConfiguredError } from './platformError'
import type { BulkSend, BulkSendDetail } from './realbot'

/**
 * Envíos de SMS leídos de Inalambria, a través de la API local.
 *
 * Es lo mismo que `realbot.ts` hace con WhatsApp: de aquí sale la hora real en
 * que salió cada base, en vez de la hora en que alguien marcó la casilla.
 *
 * Los envíos llegan con la misma forma que los de RealBot a propósito: así el
 * cruce con los archivos de SharePoint —por lote y por cantidad— es el mismo
 * código para los dos canales.
 */

export interface SmsSend extends BulkSend {
  /** Solo en los programados: la hora a la que quedó de salir */
  scheduledAt: string | null
  /** Lo que costó el envío, que es lo que muestra el panel */
  amount: number | null
}

/** Envíos de SMS de un día. Sin fecha devuelve los más recientes */
export async function fetchSmsSends(date?: string): Promise<SmsSend[]> {
  const query = date ? `?date=${encodeURIComponent(date)}` : ''

  const response = await fetch(`/api/inalambria/sends${query}`)

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    const motivo = body?.error ?? `Inalambria respondió ${response.status}.`

    // Sin llave configurada no hay nada que consultar, y eso no es una falla:
    // el envío se marca con la hora del marcado y no se avisa nada
    if (response.status === 503) throw new PlatformNotConfiguredError(motivo)

    throw new Error(motivo)
  }

  return ((await response.json()) as { sends: SmsSend[] }).sends
}

/**
 * El detalle de un envío: a qué números salió y a qué hora.
 *
 * `phones` es lo que permite saber **qué archivo** fue: se comparan con los
 * números de la base de SharePoint. Cruzar por cantidad falla el día que salen
 * dos bases del mismo tamaño; cruzar por números no.
 */
export interface SmsSendDetail extends BulkSendDetail {
  /** Los destinatarios del envío, ya sin el 57 del país */
  phones: string[]
}

export async function fetchSmsSendDetail(
  jobId: string,
): Promise<SmsSendDetail> {
  const response = await fetch(
    `/api/inalambria/sends/${encodeURIComponent(jobId)}`,
  )

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    const motivo = body?.error ?? `Inalambria respondió ${response.status}.`

    if (response.status === 503) throw new PlatformNotConfiguredError(motivo)

    throw new Error(motivo)
  }

  return (await response.json()) as SmsSendDetail
}
