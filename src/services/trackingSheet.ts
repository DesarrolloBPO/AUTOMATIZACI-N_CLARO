/**
 * Armado de la hoja del Excel de seguimiento, en XML de Excel.
 *
 * Va aparte de trackingTemplate para que no dependa del navegador: aquí solo
 * se manipulan cadenas, así que se puede probar con node.
 */

/** Índices de estilo de la plantilla, tal como quedaron en xl/styles.xml */
export const STYLE = {
  /** Encabezado: texto blanco sobre azul 002060, centrado y con borde */
  header: 1,
  /** Solo la fuente de la plantilla; para las celdas vacías de la derecha */
  plain: 2,
  /** Fecha corta, con borde y centrada */
  date: 3,
  /** Texto o número, con borde y centrado */
  text: 4,
  /** Hora, con borde y centrada */
  time: 5,
  /** Encabezado del bloque de totales */
  summaryHeader: 6,
} as const

export interface Cell {
  /** null deja la celda vacía pero con su estilo */
  value: string | number | null
  style: number
}

/** Las celdas ausentes no se escriben: la hoja queda con huecos, como Excel */
export type Grid = (Cell | undefined)[][]

/** Fecha yyyy-mm-dd al número de serie de Excel (días desde el 30/12/1899) */
export function dateSerial(value: string) {
  const [year, month, day] = value.split('-').map(Number)

  const days = Date.UTC(year, (month ?? 1) - 1, day ?? 1) / 86_400_000

  return Math.round(days + 25_569)
}

/** Hora HH:mm:ss a fracción de día, que es como Excel guarda las horas */
export function timeFraction(value: string) {
  const [hours = 0, minutes = 0, seconds = 0] = value.split(':').map(Number)

  return (hours * 3600 + minutes * 60 + seconds) / 86_400
}

function escapeXml(value: string) {
  return (
    value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      // Excel no abre el archivo si el texto trae caracteres de control
      // oxlint-disable-next-line no-control-regex
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  )
}

/** 0 -> A, 25 -> Z, 26 -> AA */
export function columnName(index: number) {
  let name = ''
  let rest = index

  while (rest >= 0) {
    name = String.fromCharCode(65 + (rest % 26)) + name
    rest = Math.floor(rest / 26) - 1
  }

  return name
}

function cellXml(cell: Cell, column: number, row: number) {
  const ref = `${columnName(column)}${row + 1}`
  const head = `<c r="${ref}" s="${cell.style}"`

  if (cell.value === null || cell.value === '') {
    return `${head}/>`
  }

  if (typeof cell.value === 'number') {
    return `${head}><v>${cell.value}</v></c>`
  }

  // Texto en línea: así no hay que tocar la tabla de cadenas de la plantilla
  return `${head} t="inlineStr"><is><t xml:space="preserve">${escapeXml(cell.value)}</t></is></c>`
}

function sheetDataXml(grid: Grid, lastColumn: number) {
  const rows = grid.map((cells, row) => {
    const xml = cells
      .map((cell, column) => (cell ? cellXml(cell, column, row) : ''))
      .join('')

    return `<row r="${row + 1}" spans="1:${lastColumn + 1}">${xml}</row>`
  })

  return `<sheetData>${rows.join('')}</sheetData>`
}

function colsXml(widths: (number | undefined)[]) {
  const cols = widths
    .map((width, index) =>
      width === undefined
        ? ''
        : `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`,
    )
    .join('')

  return cols ? `<cols>${cols}</cols>` : ''
}

/**
 * Reemplaza dimensiones, anchos y filas de la hoja de la plantilla dejando
 * intacto todo lo demás: estilos, fuente, vista y márgenes.
 */
export function patchSheet(
  xml: string,
  grid: Grid,
  widths: (number | undefined)[],
) {
  const lastColumn = Math.max(
    widths.length - 1,
    ...grid.map((cells) => cells.length - 1),
  )

  const ref = `A1:${columnName(lastColumn)}${Math.max(grid.length, 1)}`

  return xml
    .replace(/<dimension[^>]*\/>/, `<dimension ref="${ref}"/>`)
    .replace(/<cols>[\s\S]*?<\/cols>/, colsXml(widths))
    .replace(/<sheetData\s*\/>|<sheetData>[\s\S]*?<\/sheetData>/, () =>
      sheetDataXml(grid, lastColumn),
    )
}
