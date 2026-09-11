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
 * La dinámica sale **filtrada a los interesados**, que son los que van en rojo
 * —el duplicado contra el catálogo, o todas las de mayúsculas en los canales
 * que ya cambiaron—:
 * se ven solo esas filas y el total de ellas. Las demás tipificaciones siguen
 * en el desplegable del filtro, desmarcadas, y en la hoja «Registros» siguen
 * estando todas las filas. Ver `ocultasLabels()`.
 *
 * Se arma con el escritor propio (`xlsxWriter.ts`) y no con SheetJS: el rojo
 * es parte del pedido y la versión libre de SheetJS no escribe colores.
 */

import {
  BLANK_LABEL,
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
  /**
   * Los interesados, que son los que van en rojo: las filas duplicadas contra
   * el catálogo, o todas las de mayúsculas si el canal es de los que ya
   * cambiaron. Lo dice `interesadoSource` del canal.
   */
  interesados: number
  /**
   * Filas que pasaron por un agente.
   *
   * Son **todas las que vienen en mayúsculas**: la tipificación en mayúsculas
   * es la que escribe el asesor al cerrar la llamada, esté o no en el catálogo
   * de interesados. Lo que trae minúsculas no lo escribió un agente y ya quedó
   * descartado antes de llegar aquí.
   *
   * Si un canal define `agentValue`, en cambio, pasan agente solo las filas con
   * ese valor.
   */
  pasaronAgente: number
  /** Filas tipificadas con algo que el catálogo no lista */
  fueraDeCatalogo: number
  /** Filas sin nada en la columna de tipificación */
  sinTipificar: number
  /** De esas, las que sí traen valor: es lo que cuenta la dinámica */
  sinTipificarCount: number
  /**
   * Filas que el canal deja fuera por no ser tipificaciones: las que traen
   * minúsculas, las vacías y las de «(en blanco)». Solo en los canales que
   * piden mayúsculas.
   */
  descartadas: number
  /**
   * Los valores que quedan desmarcados en el filtro de la dinámica: los que
   * traen minúsculas y el «(en blanco)». Van tal cual aparecen en la celda,
   * que es como Excel los lista en el desplegable; el vacío va como cadena
   * vacía, que es la forma en que la dinámica nombra ese elemento.
   */
  ocultas: Set<string>
  /**
   * Las claves que hacen interesada a una fila, para saber qué va en rojo.
   *
   * Con `catalogo` son las de la lista más las que el canal tenga propias, se
   * hayan visto o no en el archivo. Con `mayusculas` son las que el archivo
   * trajo de verdad: no hay lista de la que sacarlas.
   */
  interesadosKeys: Set<string>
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

  // Interesado es lo que coincide con el catálogo y, además, lo que el canal
  // marque por sí solo, para el caso de que un reporte no traiga tipificaciones
  // sino otra cosa (así era Blaster con el «FUNC_SKILL»)
  const known = new Set([
    ...catalog.map((entry) => entry.key),
    ...rules.interesadoValues.map(normalize),
  ])

  const agentKey = rules.agentValue ? normalize(rules.agentValue) : null

  // Lo que el canal salva del filtro de mayúsculas: el «Normal clearing» de
  // Blaster y lo que se le parezca
  const permitidas = new Set(rules.lowercaseValues.map(normalize))

  const interesadasRows = new Set<number>()

  // Las tipificaciones que resultaron ser de interesados. En `mayusculas` no se
  // saben de antemano —dependen de lo que traiga el archivo— así que se van
  // juntando aquí para pintarlas de rojo y dejarlas marcadas en la dinámica
  const vistasInteresadas = new Set<string>()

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

    // El filtro de mayúsculas va antes que todo. En Voice la tipificación la
    // escribe el asesor al cerrar la llamada y siempre viene en mayúsculas,
    // así que lo demás no es una tipificación y no entra ni a las cuentas ni
    // a la dinámica: ni lo que trae minúsculas, ni lo vacío —una llamada sin
    // tipificar no la cerró nadie—, ni el «(en blanco)» que queda pegado de
    // una dinámica anterior. Todo eso sigue en la hoja de registros
    if (rules.onlyUppercase) {
      const vacia = !key
      const enBlanco = key === normalize(BLANK_LABEL)
      // La excepción del canal: viene con minúsculas y aun así es un cierre,
      // así que cuenta como que pasó agente. Interesado solo si está en el
      // catálogo, como todas las demás
      const permitida = permitidas.has(key)

      if (vacia || enBlanco || (hasLowercase(tipificacion) && !permitida)) {
        descartadas += 1
        // El vacío no tiene texto que desmarcar en el filtro: se señala con la
        // cadena vacía, que es como lo entiende la dinámica
        ocultas.add(vacia ? '' : String(tipificacion))

        return
      }
    }

    entries.push({ tipificacion, value })

    if (!key) {
      sinTipificar += 1

      if (normalize(value)) sinTipificarCount += 1

      return
    }

    // Con un valor propio manda ese; si no, pasó agente todo lo que quedó
    // tipificado. En Voice eso es todo lo que sobrevivió al filtro de
    // mayúsculas, coincida o no con el catálogo: el catálogo dice quién es
    // interesado, no quién habló con un agente
    if (!agentKey || key === agentKey) pasaronAgente += 1

    const enCatalogo = known.has(key)

    if (!enCatalogo) fueraDeCatalogo += 1

    // En Blaster Recu el interesado ya no es el duplicado contra el catálogo:
    // es toda tipificación en mayúsculas. Lo único que llega hasta aquí con
    // minúsculas es lo que salvó `permitidas` —el «Normal clearing»—, que pasó
    // agente pero no es interesado
    const interesada =
      enCatalogo ||
      (rules.interesadoSource === 'mayusculas' && !hasLowercase(tipificacion))

    if (interesada) {
      interesados += 1
      interesadasRows.add(index)
      vistasInteresadas.add(key)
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
    interesadosKeys:
      rules.interesadoSource === 'mayusculas' ? vistasInteresadas : known,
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

  /**
   * Solo los interesados, que son los que van en rojo: las tipificaciones
   * duplicadas contra el catálogo.
   *
   * La dinámica abre con el filtro puesto en ellos —lo demás queda desmarcado,
   * ver `ocultasLabels()`—, así que la hoja tiene que pintar lo mismo: si
   * listara todas las tipificaciones, el archivo mostraría una cosa hasta que
   * alguien pulsara «Actualizar» y otra después.
   */
  const visibles = body.filter((row) =>
    report.interesadosKeys.has(normalize(row.label)),
  )

  // Van en rojo la fila entera, así que la etiqueta y su número quedan los dos
  // en rojo, que es como se pide
  const redRows = new Set<number>()

  for (const row of visibles) {
    redRows.add(rows.length)

    rows.push([row.label, row.count])
  }

  /**
   * El total es el de lo que quedó a la vista, no el de todos los registros:
   * es lo que calcula Excel con el filtro puesto, así que actualizar la
   * dinámica no lo mueve.
   */
  rows.push([
    'Total general',
    visibles.reduce((suma, row) => suma + row.count, 0),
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
 * Los textos que van en rojo dentro de la dinámica: los de los interesados. Se
 * devuelven tal cual aparecen en las celdas, que es como la dinámica los
 * nombra.
 */
function interesadasLabels(report: Report) {
  const labels = new Set<string>()

  if (report.tipColumn < 0) return labels

  for (const row of report.sheet.rows) {
    const value = row[report.tipColumn]

    if (value != null && report.interesadosKeys.has(normalize(value))) {
      labels.add(String(value))
    }
  }

  return labels
}

/**
 * Lo que queda **desmarcado** en el filtro de la dinámica: todo lo que no va en
 * rojo.
 *
 * Así la dinámica abre mostrando solo a los interesados y su total, que es como
 * se lee el informe. Los demás valores siguen en el desplegable del filtro, sin
 * marcar: se pueden volver a marcar en Excel sin rehacer nada, y la hoja
 * «Registros» sigue teniendo todas las filas para contarlas.
 *
 * Los textos van tal cual aparecen en la celda, que es como Excel los lista. El
 * vacío —que la dinámica llama «(en blanco)»— se nombra con la cadena vacía,
 * que es lo único que lo distingue.
 */
function ocultasLabels(report: Report) {
  // `ocultas` ya trae lo que el canal descarta por no ser tipificación
  const labels = new Set<string>(report.ocultas)

  if (report.tipColumn < 0) return labels

  for (const row of report.sheet.rows) {
    const value = row[report.tipColumn]

    if (value == null || String(value).trim() === '') {
      labels.add('')

      continue
    }

    if (!report.interesadosKeys.has(normalize(value))) labels.add(String(value))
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
        hidden: ocultasLabels(report),
        red: interesadasLabels(report),
      })
    : null

  return buildWorkbook(
    [registros, resumenSheet(report, pivot)],
    pivot ?? undefined,
  )
}
