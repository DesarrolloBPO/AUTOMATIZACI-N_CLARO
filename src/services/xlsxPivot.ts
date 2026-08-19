/**
 * Tablas dinámicas de verdad dentro del .xlsx.
 *
 * No es una tabla de valores ya sumados con pinta de dinámica: es el objeto
 * PivotTable de Excel, con su panel de campos, su filtro desplegable y su
 * «Actualizar». Excel lo exige repartido en cuatro partes dentro del zip, más
 * las relaciones que las amarran:
 *
 *   pivotCacheDefinition — qué campos hay y de qué rango salen
 *   pivotCacheRecords    — una copia de los datos, que es lo que la dinámica lee
 *   pivotTable           — qué campo va en Filas, cuál en Valores y qué está filtrado
 *   worksheet            — la hoja donde vive, con los valores ya pintados
 *
 * Si algo de eso no cuadra, Excel abre el archivo con aviso de reparación, así
 * que aquí se es literal con el formato.
 */

import type { CellValue, PivotParts as WorkbookParts } from './xlsxWriter'

/**
 * Solo el campo de Filas se guarda como lista de valores distintos.
 *
 * Es lo que hace Excel: se comparó con un archivo que él mismo generó y a los
 * demás campos les deja `<sharedItems/>` vacío, con el valor repetido en cada
 * registro. Compartir los otros hacía que rechazara el archivo.
 */

export interface PivotSpec {
  /** Nombre de la dinámica, el que Excel muestra en el panel */
  name: string
  /** Hoja donde se pone; tiene que ser una de las del libro */
  sheetIndex: number
  /** Hoja de la que salen los datos */
  sourceSheet: string
  /** Encabezados del origen, en orden */
  headers: string[]
  /** Filas del origen, sin el encabezado */
  data: CellValue[][]
  /** Campo que va en Filas */
  rowField: number
  /** Campo que va en Valores, contado */
  dataField: number
  /** Cómo se llama el dato: «Cuenta de CVAON» */
  dataName: string
  /**
   * Valores del campo de filas que quedan desmarcados en el filtro.
   *
   * Es el filtro que en Voice se pone a mano para dejar fuera lo que no es una
   * tipificación: los valores siguen en la lista desplegable, pero sin marcar.
   * El vacío —que Excel lista como «(en blanco)»— se nombra con la cadena
   * vacía, que es lo único que lo distingue: no tiene texto propio.
   */
  hidden?: ReadonlySet<string>
  /**
   * Valores del campo de filas que van en rojo dentro de la dinámica: los
   * interesados. Se marcan con el formato diferencial de la dinámica, no
   * pintando celdas, para que el color aguante un «Actualizar».
   */
  red?: ReadonlySet<string>
}

/** Escapa lo que XML no admite dentro de un atributo o un texto */
function escape(value: string) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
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

/** La fecha como la escribe Excel dentro de la caché */
function isoOf(date: Date) {
  const pad = (value: number) => String(value).padStart(2, '0')

  return (
    `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}` +
    `T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
  )
}

/**
 * La clave con la que se reconoce un valor dentro de un campo de la caché.
 *
 * Los textos van en mayúsculas a propósito: Excel agrupa los valores de una
 * dinámica sin distinguir mayúsculas de minúsculas, así que «NO CONTESTA» y
 * «No contesta» son para él un solo elemento. Si aquí se guardaran por
 * separado, la lista tendría más elementos de los que Excel reconoce y las
 * referencias de la tabla apuntarían fuera de rango: el archivo no abre.
 */
function keyOf(value: CellValue) {
  if (value == null || value === '') return null
  if (value instanceof Date) return `d:${isoOf(value)}`
  if (typeof value === 'number') return `n:${value}`
  if (typeof value === 'boolean') return `b:${value ? 1 : 0}`

  return `s:${String(value).toUpperCase()}`
}

/** El XML de un valor, ya sea como elemento de la lista o dentro de un registro */
function valueXml(value: CellValue) {
  if (value == null || value === '') return '<m/>'
  if (value instanceof Date) return `<d v="${isoOf(value)}"/>`
  if (typeof value === 'number') {
    return Number.isFinite(value)
      ? `<n v="${value}"/>`
      : `<s v="${escape(String(value))}"/>`
  }
  if (typeof value === 'boolean') return `<b v="${value ? 1 : 0}"/>`

  return `<s v="${escape(String(value))}"/>`
}

/** Un campo de la caché, ya resuelto */
interface CacheField {
  name: string
  /** Valores distintos, cuando el campo se guarda como lista compartida */
  items: CellValue[] | null
  /** De la clave del valor a su posición en `items` */
  index: Map<string, number> | null
  /** Si entre esos valores hay celdas vacías */
  hasBlank: boolean
  /**
   * Por cada elemento, los textos que Excel juntó en él.
   *
   * Hace falta para el filtro: un elemento solo se puede desmarcar si TODOS
   * los textos que agrupa hay que dejarlos fuera. Si un mismo texto aparece en
   * mayúsculas y en minúsculas, Excel los junta y no hay forma de separarlos.
   */
  variants: string[][]
}

/**
 * Prepara los campos.
 *
 * Un campo con pocos valores distintos se guarda una sola vez y los registros
 * lo referencian por posición; es lo que hace Excel, y es lo que permite que un
 * campo se pueda filtrar. Los de muchos valores —un teléfono, una cuenta— van
 * con el valor repetido en cada registro: hacer la lista no serviría de nada y
 * abultaría el archivo.
 *
 * El campo de filas siempre va compartido: sin lista no hay filtro.
 */
function buildFields(spec: PivotSpec): CacheField[] {
  return spec.headers.map((header, column) => {
    if (column !== spec.rowField) {
      return {
        name: String(header),
        items: null,
        index: null,
        hasBlank: false,
        variants: [],
      }
    }

    const index = new Map<string, number>()
    const items: CellValue[] = []
    const variants: string[][] = []
    let hasBlank = false

    for (const row of spec.data) {
      const value = row[column] ?? null
      const key = keyOf(value)

      if (key === null) {
        hasBlank = true
        continue
      }

      const known = index.get(key)

      if (known !== undefined) {
        // Mismo elemento, otra forma de escribirlo
        const texto = String(value)

        if (!variants[known].includes(texto)) variants[known].push(texto)

        continue
      }

      index.set(key, items.length)
      items.push(value)
      variants.push([String(value)])
    }

    // El vacío es un elemento más de la lista, el último
    if (hasBlank) {
      index.set('', items.length)
      items.push(null)
      variants.push([])
    }

    return { name: String(header), items, index, hasBlank, variants }
  })
}

/** pivotCacheDefinition: los campos y de qué rango salen */
function cacheDefinitionXml(spec: PivotSpec, fields: CacheField[]) {
  const ref =
    `A1:${columnLetter(spec.headers.length - 1)}${spec.data.length + 1}`

  const cacheFields = fields
    .map((field) => {
      const shared =
        field.items === null
          ? '<sharedItems/>'
          : `<sharedItems${field.hasBlank ? ' containsBlank="1"' : ''} ` +
            `count="${field.items.length}">` +
            field.items.map(valueXml).join('') +
            '</sharedItems>'

      return `<cacheField name="${escape(field.name)}" numFmtId="0">${shared}</cacheField>`
    })
    .join('')

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    `r:id="rId1" refreshedVersion="8" createdVersion="8" ` +
    `minRefreshableVersion="3" recordCount="${spec.data.length}">` +
    `<cacheSource type="worksheet">` +
    `<worksheetSource ref="${ref}" sheet="${escape(spec.sourceSheet)}"/>` +
    '</cacheSource>' +
    `<cacheFields count="${fields.length}">${cacheFields}</cacheFields>` +
    '</pivotCacheDefinition>'
  )
}

/** pivotCacheRecords: la copia de los datos que lee la dinámica */
function cacheRecordsXml(spec: PivotSpec, fields: CacheField[]) {
  const records = spec.data
    .map((row) => {
      const cells = fields
        .map((field, column) => {
          const value = row[column] ?? null

          if (field.index === null) return valueXml(value)

          const position = field.index.get(keyOf(value) ?? '')

          // Un valor que no quedó en la lista se escribe tal cual
          return position === undefined
            ? valueXml(value)
            : `<x v="${position}"/>`
        })
        .join('')

      return `<r>${cells}</r>`
    })
    .join('')

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    `count="${spec.data.length}">${records}</pivotCacheRecords>`
  )
}

/** Qué elementos del campo de filas se ven y en qué orden */
export interface PivotRowItem {
  /** Posición dentro de la lista compartida del campo */
  index: number
  label: string
  hidden: boolean
}

/** Los elementos del campo de filas, con los filtrados marcados */
function rowItemsOf(spec: PivotSpec, field: CacheField): PivotRowItem[] {
  if (!field.items) return []

  return field.items.map((value, index) => {
    const label = value == null ? '' : String(value)
    const variants = field.variants[index] ?? []

    return {
      index,
      label,
      // El vacío es el único elemento sin texto —Excel lo muestra como
      // «(en blanco)»—, así que se desmarca con la cadena vacía. El resto,
      // solo si todas las formas de escribirlo hay que dejarlas fuera: Excel
      // no puede filtrar una y dejar la otra
      hidden:
        variants.length === 0
          ? value == null && (spec.hidden?.has('') ?? false)
          : variants.every((texto) => spec.hidden?.has(texto) ?? false),
    }
  })
}

/**
 * El rojo de los interesados dentro de la dinámica.
 *
 * Va como `<formats>`: una entrada por elemento, apuntando al formato
 * diferencial (`dxf`) de styles.xml. `dataOnly="0"` hace que tome la etiqueta y
 * su número, no solo uno de los dos.
 */
function formatsXml(spec: PivotSpec, items: PivotRowItem[]) {
  if (!spec.red?.size) return ''

  const marcadas = items.filter(
    (item) => !item.hidden && spec.red?.has(item.label),
  )

  if (marcadas.length === 0) return ''

  const formats = marcadas
    .map(
      (item) =>
        '<format dxfId="0"><pivotArea dataOnly="0" fieldPosition="0">' +
        `<references count="1"><reference field="${spec.rowField}" count="1">` +
        `<x v="${item.index}"/></reference></references>` +
        '</pivotArea></format>',
    )
    .join('')

  return `<formats count="${marcadas.length}">${formats}</formats>`
}

/** pivotTable: qué va en Filas, qué en Valores y qué está desmarcado */
function pivotTableXml(
  spec: PivotSpec,
  fields: CacheField[],
  items: PivotRowItem[],
) {
  const visible = items.filter((item) => !item.hidden)

  // Fila 3 los encabezados, de la 4 en adelante los datos, y el total al final
  const last = 3 + visible.length + 1

  const pivotFields = fields
    .map((_, column) => {
      if (column === spec.rowField) {
        const list = items
          .map(
            (item) =>
              `<item${item.hidden ? ' h="1"' : ''} x="${item.index}"/>`,
          )
          .join('')

        return (
          '<pivotField axis="axisRow" showAll="0">' +
          `<items count="${items.length + 1}">${list}<item t="default"/></items>` +
          '</pivotField>'
        )
      }

      if (column === spec.dataField) {
        return '<pivotField dataField="1" showAll="0"/>'
      }

      return '<pivotField showAll="0"/>'
    })
    .join('')

  // Aquí `x` es la posición dentro de <items>, no el índice del valor en la
  // caché. Coinciden porque los elementos se escriben en ese mismo orden, pero
  // Excel lee la posición. Sin `v` significa la primera, que es como él lo
  // escribe.
  const rowItems =
    items
      .map((item, position) => ({ item, position }))
      .filter(({ item }) => !item.hidden)
      .map(({ position }) =>
        position === 0 ? '<i><x/></i>' : `<i><x v="${position}"/></i>`,
      )
      .join('') + '<i t="grand"><x/></i>'

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    `name="${escape(spec.name)}" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" ` +
    'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" ' +
    // updatedVersion no puede ser menor que createdVersion: con 6 y 8 Excel
    // considera el archivo inconsistente y se niega a abrirlo
    'applyWidthHeightFormats="1" dataCaption="Valores" updatedVersion="8" ' +
    'minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" ' +
    'createdVersion="8" indent="0" outline="1" outlineData="1" ' +
    'multipleFieldFilters="0">' +
    // firstDataRow="1", no 2: la primera fila de datos va justo debajo del
    // encabezado. Es lo que escribe Excel para una dinámica de un solo campo.
    `<location ref="A3:B${last}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>` +
    `<pivotFields count="${fields.length}">${pivotFields}</pivotFields>` +
    `<rowFields count="1"><field x="${spec.rowField}"/></rowFields>` +
    `<rowItems count="${visible.length + 1}">${rowItems}</rowItems>` +
    '<colItems count="1"><i/></colItems>' +
    '<dataFields count="1">' +
    `<dataField name="${escape(spec.dataName)}" fld="${spec.dataField}" ` +
    'subtotal="count" baseField="0" baseItem="0"/>' +
    '</dataFields>' +
    formatsXml(spec, items) +
    '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" ' +
    'showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
    '</pivotTableDefinition>'
  )
}

/** Todo lo que hay que meter en el zip para que la dinámica exista */
export interface PivotParts extends WorkbookParts {
  /** Las filas ya calculadas, para pintarlas en la hoja */
  rows: { label: string; count: number }[]
  /** El total general */
  total: number
}

/**
 * Arma las partes de la dinámica.
 *
 * Devuelve también las filas ya calculadas: se pintan en la hoja para que el
 * archivo se vea bien en cualquier visor, y para que coincidan con lo que Excel
 * calcula al abrirlo.
 */
export function buildPivot(spec: PivotSpec): PivotParts {
  const fields = buildFields(spec)
  const rowFieldItems = rowItemsOf(spec, fields[spec.rowField])

  // Las mismas cuentas que hará Excel: cuántos valores no vacíos del campo de
  // Valores hay por cada elemento visible del campo de Filas
  const counts = new Map<number, number>()
  const rowIndex = fields[spec.rowField].index

  for (const row of spec.data) {
    const position = rowIndex?.get(keyOf(row[spec.rowField] ?? null) ?? '')

    if (position === undefined) continue

    const value = row[spec.dataField] ?? null

    if (keyOf(value) === null) continue

    counts.set(position, (counts.get(position) ?? 0) + 1)
  }

  const rows = rowFieldItems
    .filter((item) => !item.hidden)
    .map((item) => ({
      label: item.label || '(en blanco)',
      count: counts.get(item.index) ?? 0,
    }))

  return {
    files: [
      {
        path: 'xl/pivotCache/pivotCacheDefinition1.xml',
        content: cacheDefinitionXml(spec, fields),
      },
      {
        path: 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels',
        content:
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" ' +
          'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" ' +
          'Target="pivotCacheRecords1.xml"/></Relationships>',
      },
      {
        path: 'xl/pivotCache/pivotCacheRecords1.xml',
        content: cacheRecordsXml(spec, fields),
      },
      {
        path: 'xl/pivotTables/pivotTable1.xml',
        content: pivotTableXml(spec, fields, rowFieldItems),
      },
      {
        path: 'xl/pivotTables/_rels/pivotTable1.xml.rels',
        content:
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" ' +
          'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" ' +
          'Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>',
      },
      {
        path: `xl/worksheets/_rels/sheet${spec.sheetIndex + 1}.xml.rels`,
        content:
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" ' +
          'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" ' +
          'Target="../pivotTables/pivotTable1.xml"/></Relationships>',
      },
    ],
    contentTypes:
      '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
      '<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>' +
      '<Override PartName="/xl/pivotTables/pivotTable1.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>',
    rows,
    total: rows.reduce((sum, row) => sum + row.count, 0),
  }
}
