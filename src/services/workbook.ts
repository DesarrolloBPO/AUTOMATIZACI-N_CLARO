import type * as XLSXType from 'xlsx'

/** Marca de orden de bytes UTF-8 */
const BOM = String.fromCharCode(0xfeff)

/**
 * SheetJS pesa cerca de 400 kB, y solo hace falta cuando el usuario descarga
 * o divide un archivo. Se carga la primera vez que se necesita y se reutiliza.
 */
let xlsxModule: Promise<typeof XLSXType> | null = null

export function getXlsx() {
  xlsxModule ??= import('xlsx')

  return xlsxModule
}

/** Contenido de un archivo de base, ya normalizado a filas */
export interface SheetData {
  sheetName: string
  /** Primera fila del archivo, la de encabezados */
  headers: unknown[]
  /** Filas de datos, sin el encabezado */
  rows: unknown[][]
}

/**
 * Lee un archivo de base (xlsx, xls, csv o txt) y lo deja como filas.
 * Se usa cellDates para que las fechas vuelvan a escribirse como fechas y no
 * como el número de serie de Excel.
 */
export async function parseWorkbook(buffer: ArrayBuffer): Promise<SheetData> {
  const XLSX = await getXlsx()

  const book = XLSX.read(buffer, { type: 'array', cellDates: true })

  const sheetName = book.SheetNames[0]

  if (!sheetName) {
    throw new Error('El archivo no tiene hojas.')
  }

  const sheet = book.Sheets[sheetName]

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: false,
  })

  const [headers = [], ...rows] = matrix

  return { sheetName, headers, rows }
}

/** Número de filas de datos, que es la cantidad de registros del envío */
export async function countRows(buffer: ArrayBuffer): Promise<number> {
  return (await parseWorkbook(buffer)).rows.length
}

/** Serializa filas como archivo xlsx, conservando el encabezado original */
export async function toXlsxBlob(
  data: SheetData,
  rows: unknown[][],
): Promise<Blob> {
  const XLSX = await getXlsx()

  const book = XLSX.utils.book_new()
  const sheet = XLSX.utils.aoa_to_sheet([data.headers, ...rows])

  XLSX.utils.book_append_sheet(book, sheet, data.sheetName)

  const buffer = XLSX.write(book, { bookType: 'xlsx', type: 'array' })

  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

/**
 * Separador de campos del CSV.
 *
 * Va punto y coma y no coma: Excel parte el archivo por el separador de listas
 * de Windows, que en español es el punto y coma. Con comas abre cada fila
 * entera en la columna A y toca importarla a mano.
 */
const CSV_SEPARATOR = ';'

/**
 * Serializa filas como CSV UTF-8, un campo por columna al abrirlo en Excel.
 * Lleva BOM al inicio: sin él, Excel abre el archivo en ANSI y rompe las tildes
 * y la ñ. SheetJS entrecomilla solo los valores que traen el separador dentro.
 */
export async function toCsvBlob(
  data: SheetData,
  rows: unknown[][],
): Promise<Blob> {
  const XLSX = await getXlsx()

  const sheet = XLSX.utils.aoa_to_sheet([data.headers, ...rows])
  const csv = XLSX.utils.sheet_to_csv(sheet, { FS: CSV_SEPARATOR })

  return new Blob([BOM, csv], { type: 'text/csv;charset=utf-8;' })
}

/**
 * Reparte las filas en la cantidad de partes pedida.
 * Si no dividen exacto, las primeras partes se llevan una fila de más para que
 * no quede una última parte desproporcionada.
 */
export function splitIntoParts(
  rows: unknown[][],
  parts: number,
): unknown[][][] {
  if (parts < 2) return [rows]

  const total = rows.length
  const base = Math.floor(total / parts)
  const extra = total % parts

  const chunks: unknown[][][] = []
  let start = 0

  for (let index = 0; index < parts; index += 1) {
    const size = base + (index < extra ? 1 : 0)

    chunks.push(rows.slice(start, start + size))
    start += size
  }

  return chunks
}

/** Genera un xlsx a partir de una matriz de valores ya lista */
export async function buildXlsxFromRows(
  rows: unknown[][],
  sheetName: string,
): Promise<Blob> {
  const XLSX = await getXlsx()

  const book = XLSX.utils.book_new()
  const sheet = XLSX.utils.aoa_to_sheet(rows)

  // Ancho de columna aproximado al contenido más largo de cada una
  sheet['!cols'] = (rows[0] ?? []).map((_, column) => {
    const longest = rows.reduce((max, row) => {
      const value = row[column]

      return Math.max(max, value == null ? 0 : String(value).length)
    }, 10)

    return { wch: Math.min(longest + 2, 40) }
  })

  XLSX.utils.book_append_sheet(book, sheet, sheetName)

  const buffer = XLSX.write(book, { bookType: 'xlsx', type: 'array' })

  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

/**
 * Clave con la que se emparejan las columnas de archivos distintos.
 * Una columna sin encabezado se empareja por su posición, que es lo único
 * que la identifica.
 */
function headerKey(value: unknown, column: number) {
  const text = value == null ? '' : String(value).trim()

  return text || `__columna${column}`
}

/**
 * Apila varias hojas en una sola, emparejando las columnas por su encabezado.
 *
 * Es lo que hacía `pd.concat`: si un archivo trae una columna que los otros no,
 * la columna queda igual y las filas que no la tienen se rellenan vacías, en
 * vez de correrse y desalinear todo el archivo.
 */
export function mergeSheets(sheets: SheetData[]): SheetData {
  if (sheets.length === 0) {
    throw new Error('No hay archivos para unir.')
  }

  const headers: unknown[] = []
  const position = new Map<string, number>()
  const rows: unknown[][] = []

  for (const sheet of sheets) {
    // A qué columna del resultado va cada columna de este archivo
    const target = sheet.headers.map((header, column) => {
      const key = headerKey(header, column)
      const known = position.get(key)

      if (known !== undefined) return known

      position.set(key, headers.length)
      headers.push(header)

      return headers.length - 1
    })

    for (const row of sheet.rows) {
      const merged: unknown[] = []

      row.forEach((value, column) => {
        merged[target[column] ?? column] = value
      })

      rows.push(merged)
    }
  }

  // Todas las filas con el mismo ancho: los huecos quedan vacíos, no corridos
  for (const row of rows) {
    for (let column = 0; column < headers.length; column += 1) {
      row[column] ??= null
    }

    row.length = headers.length
  }

  return { sheetName: sheets[0].sheetName, headers, rows }
}
