import { dateSerial, timeFraction, STYLE } from './trackingSheet'
import type { Cell, Grid } from './trackingSheet'
import type { Channel, SendGroup, SendRecord } from '../data/sends'

/**
 * El Excel sale de la plantilla src/docs/seguimientoMensajes.xlsx: encabezados
 * Fecha | Canal | Hora envio | Grupo | Cantidad enviada y el bloque de totales
 * a la derecha. Aquí solo se decide qué va en cada celda; los colores, la
 * fuente y los bordes los pone la plantilla.
 */
export type TrackingColumnKey =
  | 'date'
  | 'channel'
  | 'time'
  | 'group'
  | 'quantity'
  | 'campaign'
  | 'fileName'

/** Los nombres de grupo de la plantilla no son los mismos que los internos */
const groupLabels: Record<SendGroup, string> = {
  RECUPERACIONES: 'Recuperaciones',
  OUT: 'Out',
}

interface TrackingColumn {
  key: TrackingColumnKey
  label: string
  /** Ancho de la columna, tomado de la plantilla */
  width: number
  /** Las cinco de la plantilla vienen marcadas; el resto son opcionales */
  byDefault: boolean
  /** Cómo se escribe el valor en la hoja, y con qué estilo de la plantilla */
  kind: 'date' | 'time' | 'text'
  value: (send: SendRecord) => string | number | null
}

export const trackingColumns: TrackingColumn[] = [
  {
    key: 'date',
    label: 'Fecha',
    width: 10.08984375,
    byDefault: true,
    kind: 'date',
    value: (send) => send.date,
  },
  {
    key: 'channel',
    label: 'Canal',
    width: 9.54296875,
    byDefault: true,
    kind: 'text',
    value: (send) => send.channel,
  },
  {
    key: 'time',
    label: 'Hora envio',
    width: 9.90625,
    byDefault: true,
    kind: 'time',
    value: (send) => send.time,
  },
  {
    key: 'group',
    label: 'Grupo',
    width: 14.453125,
    byDefault: true,
    kind: 'text',
    value: (send) => groupLabels[send.group],
  },
  {
    key: 'quantity',
    label: 'Cantidad enviada',
    width: 15.81640625,
    byDefault: true,
    kind: 'text',
    value: (send) => send.quantity ?? null,
  },
  {
    key: 'campaign',
    label: 'Campaña',
    width: 22,
    byDefault: false,
    kind: 'text',
    value: (send) => send.campaign ?? '',
  },
  {
    key: 'fileName',
    label: 'Archivo',
    width: 40,
    byDefault: false,
    kind: 'text',
    value: (send) => send.fileName ?? '',
  },
]

export const defaultTrackingColumns: TrackingColumnKey[] = trackingColumns
  .filter((column) => column.byDefault)
  .map((column) => column.key)

/** Bloque de totales que la plantilla lleva en G3:J4 */
const SUMMARY: { label: string; channel: Channel; group: SendGroup }[] = [
  {
    label: 'WhatsAppRecuperacion',
    channel: 'WhatsApp',
    group: 'RECUPERACIONES',
  },
  { label: 'SMSRecuperacion', channel: 'SMS', group: 'RECUPERACIONES' },
  { label: 'WhatsAppOut', channel: 'WhatsApp', group: 'OUT' },
  { label: 'SMSOut', channel: 'SMS', group: 'OUT' },
]

/** Anchos de las cuatro columnas del bloque de totales, como en la plantilla */
const SUMMARY_WIDTHS = [21.36328125, 16.08984375, 12.54296875, 7.36328125]

/** Fila del bloque de totales: los rótulos van en la 3 y las sumas en la 4 */
const SUMMARY_LABEL_ROW = 2
const SUMMARY_VALUE_ROW = 3

/** Suma las cantidades de un canal y grupo; null si no hubo envíos */
function totalFor(
  sends: SendRecord[],
  channel: Channel,
  group: SendGroup,
): number | null {
  const matches = sends.filter(
    (send) => send.channel === channel && send.group === group,
  )

  if (matches.length === 0) return null

  return matches.reduce((total, send) => total + (send.quantity ?? 0), 0)
}

/**
 * Los envíos del más antiguo al más reciente, que es el orden de la hoja.
 *
 * La fecha es yyyy-mm-dd y la hora HH:mm:ss, así que ordenan como texto.
 */
export function orderedSends(sends: SendRecord[]): SendRecord[] {
  return [...sends].sort((a, b) =>
    a.date === b.date
      ? a.time.localeCompare(b.time)
      : a.date.localeCompare(b.date),
  )
}

/** Un total del bloque de la derecha: cuánto salió por ese canal y grupo */
export interface TrackingTotal {
  label: string
  /** null cuando no hubo envíos de ese canal y grupo */
  total: number | null
}

/** El bloque de totales de la plantilla, el mismo que va en G3:J4 */
export function trackingTotals(sends: SendRecord[]): TrackingTotal[] {
  return SUMMARY.map((item) => ({
    label: item.label,
    total: totalFor(sends, item.channel, item.group),
  }))
}

/** El valor de una columna tal como se lee en pantalla */
function displayOf(column: TrackingColumn, send: SendRecord) {
  const value = column.value(send)

  if (value === null || value === '') return ''

  if (column.kind === 'date') {
    const [year, month, day] = String(value).split('-')

    return `${day}/${month}/${year}`
  }

  if (typeof value === 'number') return value.toLocaleString('es-CO')

  return String(value)
}

/** La hoja de seguimiento tal como se va a ver, sin pasar por Excel */
export interface TrackingPreview {
  columns: { key: TrackingColumnKey; label: string }[]
  rows: { id: string; cells: string[] }[]
  totals: TrackingTotal[]
}

/**
 * Lo mismo que va a quedar en el Excel, listo para pintarlo en pantalla.
 *
 * Sale de las mismas columnas, el mismo orden y los mismos totales que
 * `buildTrackingGrid`: lo que se ve en el panel es lo que trae el archivo.
 */
export function trackingPreview(
  sends: SendRecord[],
  selected: TrackingColumnKey[],
): TrackingPreview {
  const columns = trackingColumns.filter((column) =>
    selected.includes(column.key),
  )

  return {
    columns: columns.map((column) => ({
      key: column.key,
      label: column.label,
    })),
    rows: orderedSends(sends).map((send) => ({
      id: send.id,
      cells: columns.map((column) => displayOf(column, send)),
    })),
    totals: trackingTotals(sends),
  }
}

/** La celda de un envío, ya convertida a lo que Excel espera */
function cellOf(column: TrackingColumn, send: SendRecord): Cell {
  const value = column.value(send)

  if (value === null || value === '') {
    return { value: null, style: STYLE.text }
  }

  if (column.kind === 'date') {
    return { value: dateSerial(String(value)), style: STYLE.date }
  }

  if (column.kind === 'time') {
    return { value: timeFraction(String(value)), style: STYLE.time }
  }

  return { value, style: STYLE.text }
}

/**
 * Arma la cuadrícula de la hoja con las columnas elegidas.
 * El orden de las columnas es el de trackingColumns, no el de selección, y las
 * filas van del envío más antiguo al más reciente para que la hoja se lea de
 * arriba hacia abajo en el orden en que se enviaron las bases.
 */
export function buildTrackingGrid(
  sends: SendRecord[],
  selected: TrackingColumnKey[],
): { grid: Grid; widths: (number | undefined)[] } {
  const columns = trackingColumns.filter((column) =>
    selected.includes(column.key),
  )

  const ordered = orderedSends(sends)

  // El bloque de totales va en la columna G, salvo que las columnas elegidas
  // lleguen hasta allá: entonces se corre para dejar una columna de por medio
  const summaryStart = Math.max(6, columns.length + 1)
  const lastColumn = Math.max(9, summaryStart + SUMMARY.length - 1)

  // La hoja llega al menos hasta la fila 4, donde termina el bloque de totales
  const rowCount = Math.max(ordered.length + 1, SUMMARY_VALUE_ROW + 1)

  const grid: Grid = Array.from({ length: rowCount }, () => [])

  columns.forEach((column, index) => {
    grid[0][index] = { value: column.label, style: STYLE.header }
  })

  ordered.forEach((send, index) => {
    columns.forEach((column, position) => {
      grid[index + 1][position] = cellOf(column, send)
    })
  })

  // Las celdas de la derecha van vacías pero con la fuente de la plantilla
  for (let row = 0; row < rowCount; row += 1) {
    for (let column = columns.length; column <= lastColumn; column += 1) {
      grid[row][column] = { value: null, style: STYLE.plain }
    }
  }

  trackingTotals(ordered).forEach((item, index) => {
    const column = summaryStart + index

    grid[SUMMARY_LABEL_ROW][column] = {
      value: item.label,
      style: STYLE.summaryHeader,
    }

    grid[SUMMARY_VALUE_ROW][column] = { value: item.total, style: STYLE.text }
  })

  const widths: (number | undefined)[] = []

  columns.forEach((column, index) => {
    widths[index] = column.width
  })

  SUMMARY_WIDTHS.forEach((width, index) => {
    widths[summaryStart + index] = width
  })

  return { grid, widths }
}

/** Descarga la plantilla y le mete las filas del seguimiento */
export async function buildTrackingWorkbook(
  sends: SendRecord[],
  selected: TrackingColumnKey[],
): Promise<Blob> {
  // La plantilla y jszip solo hacen falta al momento de exportar
  const { buildFromTemplate } = await import('./trackingTemplate')

  const { grid, widths } = buildTrackingGrid(sends, selected)

  return buildFromTemplate(grid, widths)
}

/** Nombre del archivo, con la fecha del día para no pisar descargas anteriores */
export function trackingFileName(now: Date) {
  const pad = (value: number) => String(value).padStart(2, '0')

  const stamp =
    `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`

  return `seguimientoMensajes ${stamp}.xlsx`
}
