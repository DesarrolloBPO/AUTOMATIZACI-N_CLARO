/**
 * Escritor de Excel con estilos.
 *
 * La versión libre de SheetJS lee y escribe datos, pero no colores ni fuentes,
 * y aquí hacen falta: las filas duplicadas van marcadas en rojo. El resto del
 * proyecto resuelve eso partiendo de una plantilla y reemplazándole la hoja
 * (`trackingTemplate.ts`), pero eso solo sirve cuando el archivo tiene siempre
 * la misma forma. Este documento no: cambia de columnas según los Excel que se
 * carguen, así que se arma desde cero.
 *
 * Un .xlsx es un zip con XML adentro. Lo que se genera es lo mínimo que Excel
 * exige para abrirlo sin avisos de reparación.
 */

/** Los estilos disponibles, en el mismo orden en que van en styles.xml */
export const STYLE = {
  normal: 0,
  /** Encabezado: negrita sobre gris */
  header: 1,
  /** El rojo de «incorrecto» de Excel: relleno claro y letra vinotinto */
  red: 2,
  /** Fecha, dd/mm/aaaa */
  date: 3,
  /** Fecha dentro de una fila marcada */
  dateRed: 4,
  /** Fila de totales: negrita con línea arriba */
  total: 5,
} as const

export type CellValue = string | number | boolean | Date | null | undefined

/** Lo que aporta una tabla dinámica al zip; lo arma `xlsxPivot.ts` */
export interface PivotParts {
  files: { path: string; content: string }[]
  contentTypes: string
}

export interface SheetSpec {
  /** Nombre de la pestaña */
  name: string
  rows: CellValue[][]
  /** Filas (índice dentro de `rows`) que van marcadas en rojo */
  redRows?: ReadonlySet<number>
  /** Filas que van con el estilo de encabezado */
  headerRows?: ReadonlySet<number>
  /** Filas que van con el estilo de totales */
  totalRows?: ReadonlySet<number>
  /** Ancho de cada columna, en caracteres */
  widths?: number[]
  /** Cuántas filas quedan fijas al desplazarse */
  freezeRows?: number
}

/** Escapa lo que XML no admite dentro de un texto */
function escape(value: string) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    // Excel rechaza los caracteres de control: con uno solo el archivo abre
    // con aviso de reparación. \p{Cc} son todos ellos; pasan el tabulador y
    // los saltos de línea, que sí son válidos dentro de una celda.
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

/** Milisegundos de un día */
const DAY = 24 * 60 * 60 * 1000

/**
 * Fecha al número de serie de Excel.
 *
 * El día 0 de Excel es el 30/12/1899, y la cuenta va en días locales: se le
 * suma el desfase horario para que una fecha no se corra un día según la zona.
 */
function toSerial(date: Date) {
  const local = date.getTime() - date.getTimezoneOffset() * 60 * 1000

  return (local - Date.UTC(1899, 11, 30)) / DAY
}

/** El XML de una celda, según lo que traiga */
function cellXml(reference: string, value: CellValue, style: number) {
  const s = style === STYLE.normal ? '' : ` s="${style}"`

  if (value == null || value === '') {
    // Una celda vacía con estilo sigue haciendo falta: es la que pinta el rojo
    return style === STYLE.normal ? '' : `<c r="${reference}"${s}/>`
  }

  if (value instanceof Date) {
    return `<c r="${reference}"${s}>${`<v>${toSerial(value)}</v>`}</c>`
  }

  if (typeof value === 'number') {
    return Number.isFinite(value)
      ? `<c r="${reference}"${s}><v>${value}</v></c>`
      : `<c r="${reference}"${s} t="inlineStr"><is><t>${escape(String(value))}</t></is></c>`
  }

  if (typeof value === 'boolean') {
    return `<c r="${reference}"${s} t="b"><v>${value ? 1 : 0}</v></c>`
  }

  // Texto en línea: evita tener que armar la tabla de cadenas compartidas
  return (
    `<c r="${reference}"${s} t="inlineStr">` +
    `<is><t xml:space="preserve">${escape(String(value))}</t></is></c>`
  )
}

/** Qué estilo le toca a una celda según su fila y su contenido */
function styleOf(spec: SheetSpec, row: number, value: CellValue) {
  if (spec.headerRows?.has(row)) return STYLE.header
  if (spec.totalRows?.has(row)) return STYLE.total

  const red = spec.redRows?.has(row) ?? false

  if (value instanceof Date) return red ? STYLE.dateRed : STYLE.date

  return red ? STYLE.red : STYLE.normal
}

function sheetXml(spec: SheetSpec) {
  const width = spec.rows.reduce((max, row) => Math.max(max, row.length), 1)
  const last = `${columnLetter(width - 1)}${Math.max(spec.rows.length, 1)}`

  const cols = spec.widths?.length
    ? '<cols>' +
      spec.widths
        .map(
          (value, index) =>
            `<col min="${index + 1}" max="${index + 1}" width="${
              Math.min(Math.max(value, 6), 80)
            }" customWidth="1"/>`,
        )
        .join('') +
      '</cols>'
    : ''

  const freeze = spec.freezeRows
    ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${spec.freezeRows}" ` +
      `topLeftCell="A${spec.freezeRows + 1}" activePane="bottomLeft" state="frozen"/>` +
      `</sheetView></sheetViews>`
    : ''

  const rows = spec.rows
    .map((row, index) => {
      const cells = row
        .map((value, column) =>
          cellXml(
            `${columnLetter(column)}${index + 1}`,
            value,
            styleOf(spec, index, value),
          ),
        )
        .join('')

      return `<row r="${index + 1}">${cells}</row>`
    })
    .join('')

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<dimension ref="A1:${last}"/>${freeze}${cols}` +
    `<sheetData>${rows}</sheetData></worksheet>`
  )
}

/** Los estilos: dos fuentes, dos rellenos y los formatos de celda que se usan */
const STYLES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts>' +
  '<fonts count="4">' +
  '<font><sz val="11"/><name val="Calibri"/></font>' +
  '<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FF1F2937"/></font>' +
  '<font><sz val="11"/><name val="Calibri"/><color rgb="FF9C0006"/></font>' +
  '<font><b/><sz val="11"/><name val="Calibri"/></font>' +
  '</fonts>' +
  '<fills count="4">' +
  '<fill><patternFill patternType="none"/></fill>' +
  '<fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>' +
  '</fills>' +
  '<borders count="2">' +
  '<border><left/><right/><top/><bottom/><diagonal/></border>' +
  '<border><left/><right/><top style="thin"><color rgb="FF94A3B8"/></top><bottom/><diagonal/></border>' +
  '</borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="6">' +
  // 0 normal
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
  // 1 encabezado
  '<xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
  // 2 rojo
  '<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
  // 3 fecha
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
  // 4 fecha en fila roja
  '<xf numFmtId="164" fontId="2" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>' +
  // 5 totales
  '<xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>' +
  '</cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  // El rojo de la tabla dinámica va aparte, como «formato diferencial»: es el
  // único que Excel conserva al actualizarla. Un relleno puesto a mano sobre
  // las celdas se pierde en cuanto se recalcula.
  '<dxfs count="1"><dxf>' +
  '<font><color rgb="FF9C0006"/></font>' +
  '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>' +
  '</dxf></dxfs>' +
  '</styleSheet>'

/**
 * Arma el .xlsx.
 *
 * Los nombres de pestaña se limpian: Excel no admite `: \ / ? * [ ]` ni más de
 * 31 caracteres, y con un nombre inválido el archivo no abre.
 */
export async function buildWorkbook(
  sheets: SheetSpec[],
  pivot?: PivotParts,
): Promise<Blob> {
  if (sheets.length === 0) {
    throw new Error('El documento no tiene hojas.')
  }

  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()

  const names = sheets.map((sheet, index) => {
    const clean = sheet.name.replace(/[:\\/?*[\]]/g, '-').slice(0, 31).trim()

    return clean || `Hoja${index + 1}`
  })

  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheets
        .map(
          (_, index) =>
            `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ` +
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
        )
        .join('') +
      (pivot?.contentTypes ?? '') +
      '</Types>',
  )

  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" ' +
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" ' +
      'Target="xl/workbook.xml"/></Relationships>',
  )

  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
      names
        .map(
          (name, index) =>
            `<sheet name="${escape(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`,
        )
        .join('') +
      '</sheets>' +
      // Va detrás de <sheets>: el esquema de Excel exige ese orden
      (pivot
        ? `<pivotCaches><pivotCache cacheId="1" r:id="rId${sheets.length + 2}"/></pivotCaches>`
        : '') +
      '</workbook>',
  )

  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets
        .map(
          (_, index) =>
            `<Relationship Id="rId${index + 1}" ` +
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
            `Target="worksheets/sheet${index + 1}.xml"/>`,
        )
        .join('') +
      `<Relationship Id="rId${sheets.length + 1}" ` +
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ' +
      'Target="styles.xml"/>' +
      (pivot
        ? `<Relationship Id="rId${sheets.length + 2}" ` +
          'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" ' +
          'Target="pivotCache/pivotCacheDefinition1.xml"/>'
        : '') +
      '</Relationships>',
  )

  zip.file('xl/styles.xml', STYLES_XML)

  sheets.forEach((sheet, index) => {
    zip.file(`xl/worksheets/sheet${index + 1}.xml`, sheetXml(sheet))
  })

  for (const file of pivot?.files ?? []) {
    zip.file(file.path, file.content)
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

/** Ancho aproximado de cada columna, según su contenido más largo */
export function autoWidths(rows: CellValue[][], max = 45) {
  const width = rows.reduce((most, row) => Math.max(most, row.length), 0)

  return Array.from({ length: width }, (_, column) => {
    const longest = rows.reduce((most, row) => {
      const value = row[column]

      if (value == null) return most
      if (value instanceof Date) return Math.max(most, 10)

      return Math.max(most, String(value).length)
    }, 8)

    return Math.min(longest + 2, max)
  })
}
