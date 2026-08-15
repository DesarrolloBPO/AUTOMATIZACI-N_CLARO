import type { BulkSendError, TimeSource } from '../services/realbot'

export type Channel = 'Voice' | 'SMS' | 'Blaster' | 'WhatsApp'

export type SendGroup = 'RECUPERACIONES' | 'OUT'

export interface SendRecord {
  id: string
  date: string
  channel: Channel
  time: string
  group: SendGroup
  /**
   * Cantidad de mensajes que **salieron bien**.
   * Los registros que vienen de SharePoint no la traen: los metadatos del
   * archivo no dicen cuántas filas tiene la base, así que quedan en null.
   * Cuando el envío se cruza con RealBot, es su successCount: si de 129
   * destinatarios uno falló, aquí quedan 128.
   */
  quantity: number | null
  /**
   * Número de lote del nombre del archivo, cuando la base venía partida.
   * Es lo que dice qué envío de RealBot le toca: el lote 4 es el cuarto
   * envío del día.
   */
  batch?: number | null
  /** Destinatarios que la plataforma no logró enviar */
  errorCount?: number | null
  /** Cuáles fueron, con el motivo que devolvió WhatsApp */
  errorRows?: BulkSendError[] | null
  /** Campaña, deducida del nombre del archivo o escrita a mano */
  campaign?: string | null
  /** Marcado como listo por el usuario */
  done?: boolean
  /** Momento en que se marcó como listo, en ISO */
  doneAt?: string | null
  /**
   * De dónde salió la hora (ver TimeSource). Sin valor, la hora es la del
   * marcado o la del archivo.
   */
  timeSource?: TimeSource | null
  /** Datos del archivo en SharePoint, solo en registros leídos por Graph */
  fileName?: string
  webUrl?: string
  sizeBytes?: number
  modifiedBy?: string
}

export const channels: Channel[] = ['Voice', 'SMS', 'Blaster', 'WhatsApp']

/** Datos de ejemplo, se usan mientras no haya conexión con SharePoint */
export const sends: SendRecord[] = [
  {
    id: 'mock-1',
    date: '2026-08-10',
    channel: 'WhatsApp',
    time: '08:32:15',
    group: 'RECUPERACIONES',
    quantity: 1250,
  },
  {
    id: 'mock-2',
    date: '2026-08-10',
    channel: 'SMS',
    time: '09:15:42',
    group: 'OUT',
    quantity: 850,
  },
  {
    id: 'mock-3',
    date: '2026-08-10',
    channel: 'WhatsApp',
    time: '10:02:11',
    group: 'OUT',
    quantity: 2400,
  },
  {
    id: 'mock-4',
    date: '2026-08-09',
    channel: 'SMS',
    time: '11:20:30',
    group: 'RECUPERACIONES',
    quantity: 620,
  },
  {
    id: 'mock-5',
    date: '2026-08-09',
    channel: 'WhatsApp',
    time: '14:05:18',
    group: 'OUT',
    quantity: 1800,
  },
  {
    id: 'mock-6',
    date: '2026-08-08',
    channel: 'SMS',
    time: '15:42:05',
    group: 'RECUPERACIONES',
    quantity: 430,
  },
]
