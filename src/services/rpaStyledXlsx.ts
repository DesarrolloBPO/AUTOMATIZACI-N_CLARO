/**
 * Escribe el resultado de RPA Excel **con el formato de la plantilla**.
 *
 * La plantilla (`public/plantilla/ejemploExcel.xlsx`) no es una hoja pelada: es
 * una Tabla de Excel con estilo bandeado —las rayas azul/blanco—, anchos de
 * columna y fuente. SheetJS en su versión libre no escribe nada de eso, así que
 * armar el archivo desde cero lo perdía: por eso al descargar salía sin rayas.
 *
 * Aquí se hace lo mismo que con el Excel de seguimiento (`trackingTemplate.ts`):
 * un .xlsx es un zip, así que se abre la plantilla y solo se le reemplazan las
 * filas de datos, dejando intactos los estilos, la Tabla y los anchos. Lo único
 * que además hay que tocar es el **rango de la Tabla**, para que las rayas
 * cubran todas las filas nuevas y no solo la de ejemplo.
 */

/** Dónde vive la hoja y la definición de la Tabla dentro del xlsx */
const SHEET_PATH = 'xl/worksheets/sheet1.xml'
const TABLE_PATH = 'xl/tables/table1.xml'

/** Escapa lo que XML no admite dentro de un texto */
function escapeXml(value: string) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    // Excel rechaza los caracteres de control: con uno solo el archivo abre con
    // aviso de reparación. Pasan el tabulador y los saltos de línea.
    .replace(/(?![\t\n\r])\p{Cc}/gu, '')
}

/** Convierte 0 en A, 25 en Z, 26 en AA… */
function columnLetter(column: number) {
  let name = ''
  let value = column

  do {
    name = String.fromCharCode(65 + (value % 26)) + name
    value = Math.floor(value / 26) - 1
  } while (value >= 0)

  return name
}

/** Una fecha como dd/mm/aaaa: se escribe como texto para no depender de estilos */
function formatDate(date: Date) {
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()}`
}

/** El XML de una celda de datos, sin estilo: la Tabla se encarga del formato */
function cellXml(reference: string, value: unknown) {
  if (value == null || value === '') return ''

  if (value instanceof Date) {
    return `<c r="${reference}" t="inlineStr"><is><t>${formatDate(value)}</t></is></c>`
  }

  if (typeof value === 'number') {
    return Number.isFinite(value)
      ? `<c r="${reference}"><v>${value}</v></c>`
      : `<c r="${reference}" t="inlineStr"><is><t>${escapeXml(String(value))}</t></is></c>`
  }

  if (typeof value === 'boolean') {
    return `<c r="${reference}" t="b"><v>${value ? 1 : 0}</v></c>`
  }

  return (
    `<c r="${reference}" t="inlineStr">` +
    `<is><t xml:space="preserve">${escapeXml(String(value))}</t></is></c>`
  )
}

/** Cuántas columnas trae la fila de encabezados de la plantilla */
function headerWidth(headerRow: string) {
  return (headerRow.match(/<c\b/g) ?? []).length
}

/**
 * Reemplaza en la hoja de la plantilla las filas de datos por las nuevas.
 *
 * Conserva tal cual la fila 1 (el encabezado, con su formato) y escribe las
 * filas 2 en adelante. También reescribe el `<dimension>` para que abarque
 * todo.
 */
function patchSheet(sheet: string, rows: unknown[][]) {
  const headerMatch = sheet.match(/<row r="1"[^>]*>[\s\S]*?<\/row>/)
  const headerRow = headerMatch ? headerMatch[0] : ''

  const cols = Math.max(
    headerWidth(headerRow),
    rows.reduce((max, row) => Math.max(max, row.length), 0),
  )

  const dataRows = rows
    .map((row, index) => {
      const r = index + 2
      const cells = row
        .map((value, column) => cellXml(`${columnLetter(column)}${r}`, value))
        .join('')

      return `<row r="${r}">${cells}</row>`
    })
    .join('')

  const lastCell = `${columnLetter(cols - 1)}${rows.length + 1}`

  return sheet
    .replace(
      /<dimension ref="[^"]*"\/>/,
      `<dimension ref="A1:${lastCell}"/>`,
    )
    .replace(
      /<sheetData>[\s\S]*?<\/sheetData>/,
      `<sheetData>${headerRow}${dataRows}</sheetData>`,
    )
}

/**
 * Estira el rango de la Tabla para que cubra las filas nuevas.
 *
 * Sin esto las rayas se quedarían solo en la fila de ejemplo: el bandeado lo
 * pinta Excel sobre el rango de la Tabla, así que si el rango no crece, las
 * filas de más salen sin formato. Se mantienen las mismas columnas.
 */
function patchTable(table: string, rowCount: number) {
  return table
    .replace(
      /(\bref=")A1:([A-Z]+)\d+(")/,
      (_match, prefix, lastCol, suffix) =>
        `${prefix}A1:${lastCol}${rowCount + 1}${suffix}`,
    )
    // La plantilla viene en modo «fila de inserción» (una Tabla casi vacía); con
    // datos reales ese atributo sobra y puede confundir a Excel
    .replace(/\sinsertRow="1"/, '')
}

/**
 * El .xlsx del resultado, con el formato de la plantilla y las filas dadas.
 *
 * `templateBuffer` son los bytes de la plantilla; `rows` son las filas de datos
 * ya acomodadas a sus columnas (sin el encabezado, que sale de la plantilla).
 */
export async function buildRpaXlsx(
  templateBuffer: ArrayBuffer,
  rows: unknown[][],
): Promise<Blob> {
  const { default: JSZip } = await import('jszip')

  const zip = await JSZip.loadAsync(templateBuffer)

  const sheet = await zip.file(SHEET_PATH)?.async('string')

  if (!sheet) {
    throw new Error('La plantilla no tiene la hoja esperada.')
  }

  zip.file(SHEET_PATH, patchSheet(sheet, rows))

  // La Tabla es opcional: una plantilla que no la tenga se escribe igual, solo
  // que sin rayas que estirar
  const table = await zip.file(TABLE_PATH)?.async('string')

  if (table) {
    zip.file(TABLE_PATH, patchTable(table, rows.length))
  }

  return zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    mimeType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}
