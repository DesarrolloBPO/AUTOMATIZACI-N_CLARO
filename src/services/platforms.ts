import { fetchSmsSendDetail, fetchSmsSends } from './inalambria'
import { fetchBulkSendDetail, fetchBulkSends } from './realbot'
import type { Platform } from '../hooks/usePlatformSync'
import type { Channel } from '../data/sends'

/**
 * Las plataformas por las que salen las bases.
 *
 * Cada canal sale por una: los WhatsApp por RealBot y los SMS por Inalambria.
 * De ellas se saca la hora real del envío, que es la que va al seguimiento en
 * vez de la hora en que alguien marcó la casilla.
 *
 * Voice y Blaster no tienen plataforma: los marca la operación a mano.
 */

export const REALBOT: Platform = {
  channel: 'WhatsApp',
  label: 'RealBot',
  fetchSends: fetchBulkSends,
  fetchDetail: fetchBulkSendDetail,
}

export const INALAMBRIA: Platform = {
  channel: 'SMS',
  label: 'Inalambria',
  fetchSends: fetchSmsSends,
  // El detalle del panel sí separa entregados de fallidos y trae la hora de
  // cada mensaje, así que la hora sale del último que salió, no del arranque
  fetchDetail: (jobId) => fetchSmsSendDetail(jobId),
  // Y trae los números: con eso se sabe qué archivo fue sin depender de que
  // las cantidades cuadren
  fetchPhones: async (jobId) => (await fetchSmsSendDetail(jobId)).phones,
}

/** La plataforma de un canal, o null si ese canal se marca a mano */
export function platformFor(channel: Channel): Platform | null {
  if (channel === 'WhatsApp') return REALBOT
  if (channel === 'SMS') return INALAMBRIA

  return null
}
