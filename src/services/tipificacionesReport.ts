/**
 * El documento que entrega el módulo de tipificaciones.
 *
 * Los Excel que se cargan se tratan como uno solo: dos lotes de la misma base
 * son un único conjunto de registros, y todo —comparación, cuentas y
 * documento— sale de ahí. Es lo que pasa en la operación: la base se partió
 * para gestionarla, pero el resultado es uno.
 *
 * El documento tiene dos hojas:
 *
 *   «Registros» — todas las filas, con las de los interesados en rojo.
 *   «Resumen»   — la tabla dinámica: la tipificación en las filas y en los
 *                 valores la cuenta de CVAON (o de NUMERO1 si no hay CVAON).
 *
 * Se arma con el escritor propio (`xlsxWriter.ts`) y no con SheetJS: el rojo
 * es parte del pedido y la versión libre de SheetJS no escribe colores.
 */

import {
  buildSummary,
  columnName,
  findTipificacionColumn,
  findValueColumn,
  hasLowercase,
  normalize,
  scoreColumns,
} from './tipificaciones'
import type {
  CatalogEntry,
  ChannelRules,
  SummaryRow,
} from './tipificaciones'
import { mergeSheets } from './workbook'
import type { SheetData } from './workbook'
import { autoWidths, buildWorkbook } from './xlsxWriter'
import type { CellValue, SheetSpec } from './xlsxWriter'
import { buildPivot } from './xlsxPivot'
import type { PivotParts } from './xlsxPivot'

/** Columnas elegidas a mano, cuando la detección no acertó */
export interface ColumnChoice {
  tipificacion?: number | null
  value?: number | null
}

export interface Report {
  /** Los registros de todos los archivos, apilados y alineados por encabezado */
  sheet: SheetData
  /** Columna de la que salen las tipificaciones */
  tipColumn: number
  /** Columna que se cuenta en el resumen; -1 si no hay y se cuentan filas */
  valueColumn: number
  /** Cómo se llama esa columna, para decirlo en pantalla y en el Excel */
  valueLabel: string
  /** Índices (sobre sheet.rows) de las filas de interesados */
  interesadasRows: Set<number>
  summary: SummaryRow[]

  /** Filas de todos los archivos juntos */
  registros: number
  /** Filas cuya tipificación está en el catálogo: los interesados */
  interesados: number
  /**
   * Filas que pasaron por un agente. En Voice son los mismos interesados; en
   * Blaster, las de «normal clearing».
   */
  pasaronAgente: number
  /** Filas tipificadas con algo que el catálogo no lista */
  fueraDeCatalogo: number
  /** Filas sin nada en la columna de tipificación */
  sinTipificar: number
  /** De esas, las que sí traen valor: es lo que cuenta la dinámica */
  sinTipificarCount: number
  /** Filas descartadas por traer minúsculas, cuando el canal lo pide */
  descartadas: number
  /**
   * Los valores que quedan desmarcados en el filtro de la dinámica: los que
   * traen minúsculas. Van tal cual aparecen en la celda, que es como Excel los
   * lista en el desplegable.
   */
  ocultas: Set<string>
  /** Las claves del catálogo, para saber qué filas de la dinámica van en rojo */
  catalogKeys: Set<string>
  /** El total de la dinámica, incluyendo las filas sin tipificar */
  cantidad: number
}

/**
 * Junta los archivos y calcula todo, sin generar el .xlsx.
 *
 * Se separa del armado del archivo porque la pantalla necesita las cuentas
 * antes, y aunque el usuario nunca descargue el documento.
 */
export function buildReport(
  sheets: SheetData[],
  catalog: CatalogEntry[],
  rules: ChannelRules,
  choice: ColumnChoice = {},
): Report {
  if (sheets.length === 0) {
    throw new Error('No hay archivos cargados.')
  }

  // Primero se apilan: de aquí en adelante es un solo conjunto de registros
  const sheet = mergeSheets(sheets)

  const tipColumn =
    choice.tipificacion ??
    findTipificacionColumn(
      scoreColumns(sheet, catalog),
      sheet.headers,
      rules.headers,
    )

  const valueColumn = choice.value ?? findValueColumn(sheet.headers)

  const known = new Set(catalog.map((entry) => entry.key))
  const agentKey = rules.agentValue ? normalize(rules.agentValue) : null

  const interesadasRows = new Set<number>()

  let interesados = 0
  let pasaronAgente = 0
  let fueraDeCatalogo = 0
  let sinTipificar = 0
  let sinTipificarCount = 0
  let descartadas = 0

  const ocultas = new Set<string>()
  const entries: { tipificacion: unknown; value: unknown }[] = []

  sheet.rows.forEach((row, index) => {
    const tipificacion = tipColumn < 0 ? null : row[tipColumn]
    const key = normalize(tipificacion)

    // Sin columna de valor se cuenta la fila, que es lo único que hay
    const value = valueColumn < 0 ? 1 : row[valueColumn]

    // El filtro de mayúsculas va antes que todo: lo que trae minúsculas no
    // es una tipificación y no entra ni a las cuentas ni a la dinámica
    if (rules.onlyUppercase && key && hasLowercase(tipificacion)) {
      descartadas += 1
      ocultas.add(String(tipificacion))
      return
    }

    entries.push({ tipificacion, value })

    if (!key) {
      sinTipificar += 1

      if (normalize(value)) sinTipificarCount += 1

      return
    }

    if (agentKey ? key === agentKey : known.has(key)) pasaronAgente += 1

    if (known.has(key)) {
      interesados += 1
      interesadasRows.add(index)
    } else {
      fueraDeCatalogo += 1
    }
  })

  const summary = buildSummary(entries, catalog)

  return {
    sheet,
    tipColumn,
    valueColumn,
    valueLabel:
      valueColumn < 0
        ? 'Registros'
        : columnName(sheet.headers, valueColumn),
    interesadasRows,
    summary,
    registros: sheet.rows.length,
    interesados,
    pasaronAgente,
    fueraDeCatalogo,
    sinTipificar,
    sinTipificarCount,
    descartadas,
    ocultas,
    catalogKeys: known,
    cantidad:
      summary.reduce((sum, row) => sum + row.count, 0) + sinTipificarCount,
  }
}

/** La hoja de registros: encabezado y datos, con los interesados en rojo */
function registrosSheet(report: Report): SheetSpec {
  const rows: CellValue[][] = [
    report.sheet.headers as CellValue[],
    ...(report.sheet.rows as CellValue[][]),
  ]

  // El encabezado corrió todo una fila, así que las marcas también
  const redRows = new Set([...report.interesadasRows].map((row) => row + 1))

  return {
    name: 'Registros',
    rows,
    redRows,
    headerRows: new Set([0]),
    // Las anchuras se miden sobre las primeras filas: recorrer cien mil para
    // afinar un ancho de columna no compensa
    widths: autoWidths(rows.slice(0, 200)),
    freezeRows: 1,
  }
}

/**
 * La hoja de la dinámica.
 *
 * Los valores se pintan además de crear el objeto PivotTable: así el archivo se
 * ve bien en cualquier visor y no queda una hoja en blanco hasta que Excel la
 * actualice. Las celdas coinciden con lo que Excel calcula, porque salen de la
 * misma cuenta.
 */
function resumenSheet(
  report: Report,
  pivot: PivotParts | null,
): SheetSpec {
  const title = `Cuenta de ${report.valueLabel}`

  // Las dos primeras filas van vacías: la dinámica arranca en A3, que es donde
  // Excel la pone y donde apunta su `location`
  const rows: CellValue[][] = [[], [], ['Etiquetas de fila', title]]

  const body = pivot
    ? pivot.rows
    : [
        ...report.summary.map((row) => ({
          label: row.label,
          count: row.count,
        })),
        ...(report.sinTipificar > 0
          ? [{ label: '(en blanco)', count: report.sinTipificarCount }]
          : []),
      ]

  // Las filas de interesados van en rojo dentro de la dinámica: en Voice las
  // que coinciden con el tipificador, en Blaster los func_skill del catálogo
  const redRows = new Set<number>()

  for (const row of body) {
    if (report.catalogKeys.has(normalize(row.label))) redRows.add(rows.length)

    rows.push([row.label, row.count])
  }

  rows.push([
    'Total general',
    pivot ? pivot.total : report.cantidad,
  ])

  return {
    name: 'Resumen',
    rows,
    redRows,
    headerRows: new Set([2]),
    totalRows: new Set([rows.length - 1]),
    widths: autoWidths(rows, 70),
  }
}

/**
 * Los textos que van en rojo dentro de la dinámica: los que coinciden con el
 * catálogo. Se devuelven tal cual aparecen en las celdas, que es como la
 * dinámica los nombra.
 */
function interesadasLabels(report: Report) {
  const labels = new Set<string>()

  if (report.tipColumn < 0) return labels

  for (const row of report.sheet.rows) {
    const value = row[report.tipColumn]

    if (value != null && report.catalogKeys.has(normalize(value))) {
      labels.add(String(value))
    }
  }

  return labels
}

/**
 * Genera el .xlsx: los registros y, en la otra hoja, la tabla dinámica.
 *
 * Sin columna de tipificación o de valor no hay dinámica que armar —Excel
 * necesita un campo en Filas y otro en Valores—, así que en ese caso la hoja
 * sale con los valores calculados y nada más.
 */
export function buildReportWorkbook(report: Report): Promise<Blob> {
  const registros = registrosSheet(report)

  const puedeDinamica = report.tipColumn >= 0 && report.valueColumn >= 0

  const pivot = puedeDinamica
    ? buildPivot({
        name: 'TablaDinamica1',
        sheetIndex: 1,
        sourceSheet: 'Registros',
        // Los encabezados vacíos se nombran: un campo sin nombre no lo acepta
        headers: report.sheet.headers.map((_, column) =>
          columnName(report.sheet.headers, column),
        ),
        data: report.sheet.rows as CellValue[][],
        rowField: report.tipColumn,
        dataField: report.valueColumn,
        dataName: `Cuenta de ${report.valueLabel}`,
        hidden: report.ocultas,
        red: interesadasLabels(report),
      })
    : null

  return buildWorkbook(
    [registros, resumenSheet(report, pivot)],
    pivot ?? undefined,
  )
}
