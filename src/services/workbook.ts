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
/**
 * Una fila cuenta como vacía si ninguna de sus celdas trae algo escrito.
 *
 * No basta con que las celdas no sean null: hay archivos que traen filas «en
 * blanco» que en realidad tienen un espacio o una celda con formato pero sin
 * dato. Esas no son registros, así que se miran ya sin espacios.
 */
function isBlankRow(row: unknown[]) {
  return row.every((value) => value == null || String(value).trim() === '')
}

/**
 * Elige la hoja de datos de un libro con varias hojas.
 *
 * Las bases de la operación traen a veces dos hojas: una llamada **`base`** con
 * los registros reales, y una `Hoja1` —a menudo **oculta**— con un volcado más
 * grande y viejo. Excel abre en la hoja `base`, pero leer «la primera hoja» caía
 * en `Hoja1` y hacía que el archivo pareciera tener muchos más registros de los
 * que tiene (16.926 en vez de 3.126, por ejemplo).
 *
 * El orden de preferencia es:
 *  1. una hoja llamada `base` (que es como la nombra la operación),
 *  2. si no hay, la primera hoja **visible** con datos —así se saltan las hojas
 *     ocultas de apoyo—,
 *  3. y como último recurso, la primera hoja.
 *
 * Los archivos de un solo canal (`VOICE` + `Resumen`, etc.) no tienen hoja
 * `base`, así que caen en el punto 2 y siguen leyéndose igual que antes.
 */
function pickDataSheet(book: XLSXType.WorkBook): string {
  const names = book.SheetNames
  const meta = book.Workbook?.Sheets ?? []

  const hasData = (name: string) => Boolean(book.Sheets[name]?.['!ref'])

  const base = names.find(
    (name) => String(name).trim().toLowerCase() === 'base' && hasData(name),
  )

  if (base) return base

  // 0 = visible; 1 = oculta; 2 = muy oculta. Sin metadato se toma como visible
  const firstVisible = names.find(
    (name, index) => !meta[index]?.Hidden && hasData(name),
  )

  return firstVisible ?? names[0]
}

export async function parseWorkbook(buffer: ArrayBuffer): Promise<SheetData> {
  const XLSX = await getXlsx()

  const book = XLSX.read(buffer, { type: 'array', cellDates: true })

  if (book.SheetNames.length === 0) {
    throw new Error('El archivo no tiene hojas.')
  }

  const sheetName = pickDataSheet(book)

  const sheet = book.Sheets[sheetName]

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: null,
    blankrows: false,
  })

  const [headers = [], ...rows] = matrix

  // Se recortan las filas vacías del final: algunos archivos arrastran filas con
  // formato pero sin datos —a veces con un espacio suelto—, que `blankrows` no
  // quita porque para él no están del todo vacías. Contarlas hacía que el
  // archivo pareciera tener más registros de los que tiene. Solo se recorta el
  // final: un hueco en medio se respeta, para no descuadrar el archivo.
  let end = rows.length

  while (end > 0 && isBlankRow(rows[end - 1])) end -= 1

  return { sheetName, headers, rows: rows.slice(0, end) }
}

/** Número de filas de datos, que es la cantidad de registros del envío */
export async function countRows(buffer: ArrayBuffer): Promise<number> {
  return (await parseWorkbook(buffer)).rows.length
}

/**
 * Un número de celular colombiano, o null si el valor no lo es.
 *
 * Los archivos traen el número de mil formas: `3001234567`, `573001234567`,
 * `+57 300 123 4567`, y a veces como número de Excel —que llega sin ceros y en
 * notación científica si el archivo venia mal armado—. Todo eso se reduce a los
 * diez dígitos que empiezan por 3, que es como los devuelve Inalambria.
 */
export function normalizePhone(value: unknown): string | null {
  const digits = String(value ?? '').replace(/\D/g, '')

  const local = digits.length > 10 && digits.startsWith('57')
    ? digits.slice(-10)
    : digits

  return local.length === 10 && local.startsWith('3') ? local : null
}

/** Encabezados con los que la operación nombra la columna del celular */
const COLUMNA_TELEFONO =
  /(celular|telefono|teléfono|movil|móvil|numero|número|msisdn|phone|contacto)/i

/**
 * Los celulares de una base, para saber qué archivo salió en qué envío.
 *
 * Se busca primero la columna cuyo encabezado suene a teléfono; si el archivo
 * no tiene encabezados útiles —pasa—, se toma la columna que **más** celulares
 * válidos tenga, que en una base de envíos siempre es la del destinatario.
 *
 * Devuelve solo los que son celulares de verdad: así una columna de cédulas o
 * de valores no se cuela y ensucia el cruce.
 */
export function readPhones(data: SheetData): string[] {
  const columnas = Math.max(
    data.headers.length,
    ...data.rows.map((row) => row.length),
    0,
  )

  const porEncabezado = data.headers.findIndex((header) =>
    COLUMNA_TELEFONO.test(String(header ?? '')),
  )

  const validos = (index: number) =>
    data.rows
      .map((row) => normalizePhone(row[index]))
      .filter((phone): phone is string => phone !== null)

  if (porEncabezado >= 0) {
    const phones = validos(porEncabezado)

    // Un encabezado que promete teléfonos pero no los trae no sirve: se sigue
    // buscando por contenido en vez de devolver una lista vacía
    if (phones.length > 0) return phones
  }

  let mejor: string[] = []

  for (let index = 0; index < columnas; index += 1) {
    const phones = validos(index)

    if (phones.length > mejor.length) mejor = phones
  }

  return mejor
}

/** Los celulares de un archivo ya bajado */
export async function readPhonesOf(buffer: ArrayBuffer): Promise<string[]> {
  return readPhones(await parseWorkbook(buffer))
}

/**
 * Qué parte de las filas tiene que traer una columna para contar como columna
 * de teléfonos.
 *
 * Las bases de Recuperaciones traen tres —`number1` en todas las filas,
 * `number2` en un 43 % y `number3` en un 8 %—, y las tres son teléfonos del
 * mismo cliente. Pero también hay celulares sueltos escritos dentro de `NOTAS`
 * o de `DIRECCION`, que salen en un 1 o 2 % de las filas y no son una columna
 * de teléfonos. El 5 % parte las dos cosas.
 */
const MINIMO_DE_TELEFONOS = 0.05

/**
 * **Todos** los celulares de una base, de todas sus columnas de teléfono.
 *
 * Es lo que hace falta para cruzar contra los chats de Wasapi: al cliente se le
 * escribe a los números que la base trae de él, y si contesta por el segundo,
 * ese chat es de la campaña igual. `readPhones` se queda con una sola columna
 * porque para lo suyo —emparejar el archivo con el envío de la plataforma— con
 * esa sobra.
 *
 * Si ninguna columna llega al mínimo se devuelve la mejor que haya: un archivo
 * corto o raro tiene que poder cruzarse igual, aunque sea por una sola columna.
 */
export function readAllPhones(data: SheetData): string[] {
  const columnas = Math.max(
    data.headers.length,
    ...data.rows.map((row) => row.length),
    0,
  )

  const phones = new Set<string>()
  let mejor: string[] = []

  for (let index = 0; index < columnas; index += 1) {
    const validos = data.rows
      .map((row) => normalizePhone(row[index]))
      .filter((phone): phone is string => phone !== null)

    if (validos.length > mejor.length) mejor = validos

    if (validos.length >= data.rows.length * MINIMO_DE_TELEFONOS) {
      for (const phone of validos) phones.add(phone)
    }
  }

  return phones.size > 0 ? [...phones] : [...new Set(mejor)]
}

/** Todos los celulares de un archivo ya bajado */
export async function readAllPhonesOf(buffer: ArrayBuffer): Promise<string[]> {
  return readAllPhones(await parseWorkbook(buffer))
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
