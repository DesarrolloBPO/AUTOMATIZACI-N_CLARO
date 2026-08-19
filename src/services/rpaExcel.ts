/**
 * Lógica de RPA Excel: dividir una base en varios RPA y volver a unirlos.
 *
 * Es el port de la app de escritorio (RPAExcel/app.py). Allá el reparto lo
 * hacía pandas y el formato openpyxl; aquí las filas ya vienen normalizadas
 * por services/workbook.ts, así que solo queda el reparto y la unión.
 */

import type { SheetData } from './workbook'

/** Cómo se reparten los registros entre los RPA */
export type SplitMode = 'iguales' | 'fijo' | 'personalizado'

/**
 * Tamaño (en registros) de cada RPA.
 *
 * - `iguales`: el valor es el número de partes. Reparto equilibrado; las
 *   primeras se llevan un registro de más cuando no divide exacto.
 * - `fijo`: el valor son los registros por parte. Se crean tantas como hagan
 *   falta y la última lleva el resto.
 * - `personalizado`: el valor es la lista de tamaños. Si suman menos que el
 *   total, el resto va a un RPA extra; si suman más, es error.
 */
export function calcularTamanos(
  total: number,
  mode: SplitMode,
  value: number | number[],
): number[] {
  if (total <= 0) {
    throw new Error('El archivo no tiene registros para dividir.')
  }

  if (mode === 'iguales') {
    const parts = Number(value)

    if (!Number.isInteger(parts) || parts < 1) {
      throw new Error('El número de partes debe ser al menos 1.')
    }

    // Con más partes que registros habría archivos vacíos
    const capped = Math.min(parts, total)
    const base = Math.floor(total / capped)
    const extra = total % capped

    return Array.from(
      { length: capped },
      (_, index) => base + (index < extra ? 1 : 0),
    )
  }

  if (mode === 'fijo') {
    const size = Number(value)

    if (!Number.isInteger(size) || size < 1) {
      throw new Error('Los registros por parte deben ser al menos 1.')
    }

    const sizes: number[] = []
    let left = total

    while (left > 0) {
      const part = Math.min(size, left)

      sizes.push(part)
      left -= part
    }

    return sizes
  }

  const sizes = (Array.isArray(value) ? value : [value])
    .map(Number)
    .filter((size) => Number.isInteger(size) && size > 0)

  if (sizes.length === 0) {
    throw new Error('Indica al menos un tamaño válido (ej. 300, 100, 50).')
  }

  const sum = sizes.reduce((accumulated, size) => accumulated + size, 0)

  if (sum > total) {
    throw new Error(
      `La suma de los tamaños (${sum}) supera el total de registros (${total}).`,
    )
  }

  // Lo que sobra no se pierde: se va a un RPA de más
  return sum < total ? [...sizes, total - sum] : sizes
}

/**
 * El formato base con el que salen los archivos.
 *
 * Es la «plantilla» de la app de escritorio: un Excel con solo la fila de
 * encabezados. Importa porque las bases planas traen cuatro columnas y los RPA
 * necesitan veintiséis: la de RPA y las que los robots van llenando (Estado,
 * Numero cliente, Telefono…). Sin ella los archivos salen incompletos.
 */
export interface RpaTemplate {
  /** Nombre del archivo del que salió, para mostrarlo */
  name: string
  sheetName: string
  headers: unknown[]
  /** Posición de la columna «RPA», o -1 si la plantilla no la trae */
  rpaColumn: number
  /**
   * Los bytes originales del .xlsx de la plantilla.
   *
   * Guardarlos es lo que permite que el resultado salga con el mismo formato
   * —las rayas azul/blanco de la Tabla, los anchos, la fuente—: en vez de armar
   * el archivo desde cero (que pierde los estilos), se parte de estos bytes y
   * solo se les reemplazan las filas. Igual que el Excel de seguimiento.
   */
  buffer: ArrayBuffer
}

/** Plantilla que viene con la aplicación, la misma de la app de escritorio */
export const DEFAULT_TEMPLATE_URL = '/plantilla/ejemploExcel.xlsx'

/** Lee una hoja ya cargada como plantilla, conservando sus bytes originales */
export function toTemplate(
  name: string,
  data: SheetData,
  buffer: ArrayBuffer,
): RpaTemplate {
  return {
    name,
    sheetName: data.sheetName,
    headers: data.headers,
    rpaColumn: findRpaColumn(data.headers),
    buffer,
  }
}

/**
 * Acomoda las filas del archivo en las columnas de la plantilla.
 *
 * El reparto es por posición, no por nombre: la primera columna del archivo va
 * a la primera de la plantilla, y así. Es lo que hacía la app de escritorio, y
 * es lo que permite que una base de cuatro columnas salga con las veintiséis
 * que espera el robot, con el resto en blanco.
 *
 * Si el archivo trae más columnas que la plantilla, las de sobra se conservan:
 * antes perder el formato que perder datos.
 */
export function applyTemplate(
  template: RpaTemplate,
  rows: unknown[][],
): SheetData {
  const width = rows.reduce(
    (max, row) => Math.max(max, row.length),
    template.headers.length,
  )

  const headers = [...template.headers]

  while (headers.length < width) headers.push(null)

  return {
    sheetName: template.sheetName,
    headers,
    rows: rows.map((row) => {
      const shaped = [...row]

      while (shaped.length < width) shaped.push(null)

      return shaped
    }),
  }
}

/** Corta las filas en los tamaños indicados, en orden */
export function splitBySizes(
  rows: unknown[][],
  sizes: number[],
): unknown[][][] {
  const parts: unknown[][][] = []
  let start = 0

  for (const size of sizes) {
    parts.push(rows.slice(start, start + size))
    start += size
  }

  return parts
}

/** Texto de un encabezado, ya listo para comparar */
function headerText(value: unknown) {
  return value == null ? '' : String(value).trim()
}

/**
 * Posición de la columna «RPA», o -1 si el archivo no la trae.
 *
 * Es la columna que la app de escritorio marcaba con RPA1, RPA2… en cada parte,
 * para saber después de qué archivo salió cada registro.
 */
export function findRpaColumn(headers: unknown[]) {
  return headers.findIndex(
    (header) => headerText(header).toLowerCase() === 'rpa',
  )
}

/**
 * Escribe la etiqueta del RPA en todas las filas de la parte.
 *
 * Devuelve filas nuevas: las originales se reutilizan entre partes y no pueden
 * modificarse en el sitio.
 */
export function markRpaColumn(
  rows: unknown[][],
  column: number,
  label: string,
): unknown[][] {
  if (column < 0) return rows

  return rows.map((row) => {
    const copy = [...row]
    copy[column] = label

    return copy
  })
}

/**
 * Rellena hacia abajo los huecos de la primera columna.
 *
 * Viene de la app de escritorio (`ffill().fillna(" ")`): en estas bases la
 * primera columna a veces trae celdas combinadas, que al leerse dejan vacíos
 * en todas las filas menos la primera.
 */
export function fillFirstColumn(rows: unknown[][]): unknown[][] {
  let last: unknown = ' '

  return rows.map((row) => {
    const value = row[0]
    const empty = value == null || String(value).trim() === ''

    if (!empty) last = value

    return empty ? [last, ...row.slice(1)] : row
  })
}

/**
 * Nombre del archivo unido: el de la base original, sin el sufijo del RPA.
 * De `BaseClaro_40_10082026_RPA1.xlsx` sale `BaseClaro_40_10082026`.
 */
export function mergedBaseName(fileName: string) {
  const [base] = fileName.split('_RPA')

  return base || fileName
}
