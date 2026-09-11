/**
 * Comparación de tipificaciones.
 *
 * Las tipificaciones son el resultado con el que el asesor cierra cada
 * registro («CONTACTOS_EFECTIVOS-VENTA-FIJO», «…-NO VENTA-RED NEUTRA»…). El
 * catálogo de las que valen vive en public/tipificaciones/catalogo.xlsx, que es
 * el mismo Excel que usa la operación: cambiar la lista es reemplazar ese
 * archivo, sin tocar código.
 *
 * Aquí solo está lo que no depende de la pantalla: leer el catálogo, encontrar
 * en qué columna del archivo vienen las tipificaciones y contarlas.
 */

import type { SheetData } from './workbook'

/** El catálogo que viene con la aplicación */
export const CATALOG_URL = '/tipificaciones/catalogo.xlsx'

/**
 * Deja un texto listo para comparar: sin tildes, en mayúsculas y sin espacios
 * de más.
 *
 * Los espacios alrededor de los guiones también se quitan: en el catálogo hay
 * «VENTA -MOVIL» con espacio y «VENTA-FIJO» sin él, y en los archivos aparecen
 * de las dos formas. Ninguna tipificación se distingue de otra solo por eso.
 */
export function normalize(value: unknown) {
  if (value == null) return ''

  return String(value)
    .normalize('NFD')
    // \p{M} son los signos que NFD separó de su letra: la tilde de la á, la
    // virgulilla de la ñ. Así la fuente no depende de cómo el editor guarde
    // esos caracteres sueltos.
    .replace(/\p{M}/gu, '')
    .toUpperCase()
    .replace(/\s+/g, ' ')
    .replace(/\s*([-_])\s*/g, '$1')
    .trim()
}

/** Una tipificación del catálogo, con su forma original y la comparable */
export interface CatalogEntry {
  /** Tal cual está escrita en el Excel del catálogo */
  label: string
  key: string
}

/** Lee el catálogo: una tipificación por fila de la primera columna */
export function parseCatalog(data: SheetData): CatalogEntry[] {
  // El catálogo no tiene fila de encabezados: la primera fila ya es una
  // tipificación, así que la de «headers» también cuenta
  const values = [data.headers[0], ...data.rows.map((row) => row[0])]

  const seen = new Set<string>()
  const entries: CatalogEntry[] = []

  for (const value of values) {
    const key = normalize(value)

    if (!key || seen.has(key)) continue

    seen.add(key)
    entries.push({ label: String(value).trim(), key })
  }

  return entries
}

/** Qué tan bien encaja una columna con el catálogo */
export interface ColumnMatch {
  /** Posición de la columna en el archivo */
  column: number
  header: string
  /** Cuántas filas tienen algo escrito en esta columna */
  filled: number
  /** De esas, cuántas son una tipificación del catálogo */
  matched: number
  /** matched / filled, de 0 a 1 */
  score: number
  /** Cuántos valores distintos trae la columna */
  distinct: number
}

/** Nombre legible de una columna, con la letra de Excel si no tiene encabezado */
export function columnName(headers: unknown[], column: number) {
  const header = headers[column]
  const text = header == null ? '' : String(header).trim()

  return text || `Columna ${excelColumn(column)}`
}

/** Convierte 0 en A, 25 en Z, 26 en AA… */
export function excelColumn(column: number) {
  let name = ''
  let value = column

  do {
    name = String.fromCharCode(65 + (value % 26)) + name
    value = Math.floor(value / 26) - 1
  } while (value >= 0)

  return name
}

/**
 * Clave de un encabezado, más suelta que la de los valores: también se van los
 * espacios, guiones y guiones bajos.
 *
 * Es para reconocer una columna que en un archivo se llama `NUMERO1`, en otro
 * `Numero 1` y en otro `NÚMERO_1`, que son la misma.
 */
function headerKeyOf(value: unknown) {
  return normalize(value).replace(/[\s_-]/g, '')
}

/**
 * Columnas que sirven de valor en el resumen, por orden de prioridad.
 *
 * Primero `CVAON` —la cuenta, que es lo que se cuenta de verdad—; si el
 * archivo no la trae, `number1`, que es como se llama en los reportes del
 * marcador; y de último `SUSCRIPTOR`, que es lo que cuentan las dinámicas que
 * hoy se arman a mano en SEGUIMIENTO_BLASTER.
 */
export const VALUE_HEADERS = [
  ['CVAON', 'CAVON'],
  ['NUMBER1', 'NUMERO1'],
  ['SUSCRIPTOR'],
]

/**
 * Cómo llama Excel a la celda vacía en el filtro de la dinámica.
 *
 * Aparece en dos formas y las dos hay que sacarlas cuando el canal solo acepta
 * mayúsculas: la celda de verdad vacía, y el texto literal «(en blanco)» que
 * queda cuando alguien copió y pegó una dinámica anterior.
 */
export const BLANK_LABEL = '(en blanco)'

/** Si el texto trae alguna letra en minúscula */
export function hasLowercase(value: unknown) {
  return value == null ? false : /\p{Ll}/u.test(String(value))
}

/**
 * Las reglas de cada canal.
 *
 * Blaster va partido en dos porque los dos grupos no cambiaron a la vez:
 *
 * - **Recu** ya cambió. Trae la tipificación del asesor en «endresultdesc»:
 *   interesado es toda la que venga en MAYÚSCULAS, y pasó agente solo el
 *   «Normal clearing».
 * - **Out** sigue como siempre, sin tipificación de asesor: la columna trae el
 *   desenlace de la llamada, el interesado es el «FUNC_SKILL» y el que pasó
 *   agente, el «NORMAL CLEARING».
 *
 * El día que Out cambie se copian las reglas de Recu y se borra la diferencia.
 */
export interface ChannelRules {
  id: 'voice' | 'blaster-recu' | 'blaster-out'
  /** Cómo se llama en el selector de la pantalla */
  label: string
  /**
   * El canal a secas, sin el grupo.
   *
   * Es lo que entra en el nombre del documento cuando el nombre del archivo no
   * dice el canal: ahí el grupo lo pone `grupoDe`, así que meter «Blaster
   * Recu» dejaría un «Blaster Recu Recu».
   */
  canal: string
  /** Nombres con los que puede venir la columna que clasifica cada registro */
  headers: string[]
  /**
   * Si se descartan los valores que traigan minúsculas.
   *
   * El reporte mezcla las tipificaciones oficiales, que van todas en
   * mayúsculas, con textos sueltos en minúscula que no son tipificaciones. Es
   * el filtro que hoy se pone a mano sobre la dinámica.
   *
   * Se lleva por delante también **lo vacío y el «(en blanco)»**: una llamada
   * sin tipificar no la cerró ningún agente, así que no es una tipificación
   * más. Queda solo lo que está en mayúsculas.
   */
  onlyUppercase: boolean
  /**
   * Valor que marca «pasó agente».
   *
   * Con null pasa agente **todo lo que quedó tipificado**, esté o no en el
   * catálogo: todo lo que viene en mayúsculas. Esa tipificación la escribe el
   * asesor al cerrar la llamada, así que la fila pasó por un agente aunque no
   * sea de las que interesan. Así van Voice y Blaster Out.
   *
   * Con un valor, pasa agente solo ese: en Blaster Recu es el «Normal
   * clearing» y nada más. Ojo con que entonces «pasó agente» e «interesado»
   * dejan de encajar uno dentro del otro —son dos cuentas de filas distintas—,
   * y no tiene sentido restarlas ni esperar que una sea menor que la otra.
   */
  agentValue: string | null
  /**
   * Valores que por sí solos hacen interesada a una fila, además de los del
   * catálogo.
   *
   * Es para el canal que marca al interesado con un valor suelto que el
   * catálogo no lista. Hoy lo usa Blaster Out, donde no hay tipificación de
   * asesor: la marcadora deriva a un skill y eso sale como **FUNC_SKILL**. Sin
   * esto el catálogo no encajaría con nada y no se marcaría ninguna fila.
   *
   * En Voice va vacío —el interesado es el duplicado contra el catálogo— y en
   * Blaster Recu también, porque allí manda `interesadoSource`.
   */
  interesadoValues: string[]
  /**
   * Valores que son tipificación aunque traigan minúsculas.
   *
   * La excepción al filtro de mayúsculas: lo que el reporte escribe con
   * minúsculas pero sí es un cierre. Hoy es el «Normal clearing» de Blaster,
   * que cuenta como que pasó agente igual que las de mayúsculas. Sin esta
   * lista el filtro se lo llevaría por delante y esas filas no contarían en
   * ninguna parte.
   *
   * No los hace interesados: para eso siguen teniendo que estar en el
   * catálogo.
   */
  lowercaseValues: string[]
  /**
   * De dónde sale el interesado.
   *
   * - `catalogo`: el duplicado contra la lista de `catalogo.xlsx`, más lo que
   *   el canal traiga en `interesadoValues`. Es como se sacó siempre: Voice
   *   por el catálogo, Blaster Out por su «FUNC_SKILL».
   * - `mayusculas`: toda tipificación en mayúsculas es interesado, esté o no
   *   en el catálogo. Es lo que hace hoy Blaster Recu. Ojo con lo que salva
   *   `lowercaseValues`: el «Normal clearing» pasó agente, pero por venir en
   *   minúsculas **no** es interesado.
   */
  interesadoSource: 'catalogo' | 'mayusculas'
  /** Qué se explica en pantalla sobre este canal */
  hint: string
}

export const CHANNELS: ChannelRules[] = [
  {
    id: 'voice',
    label: 'Voice',
    canal: 'Voice',
    headers: ['ENDRESULTDESC', 'ENDESULTDESC', 'TIPIFICACION', 'RESULTADO'],
    onlyUppercase: true,
    agentValue: null,
    interesadoValues: [],
    lowercaseValues: [],
    interesadoSource: 'catalogo',
    hint:
      'Las tipificaciones salen de «endresultdesc». Los interesados son los ' +
      'duplicados contra el catálogo, y van en rojo. Solo cuentan las que van ' +
      'en mayúsculas: las que traen minúsculas quedan fuera de la dinámica, ' +
      'igual que el filtro que se pone a mano, junto con las vacías y las de ' +
      '«(en blanco)». Y todas las de mayúsculas cuentan como que pasaron ' +
      'agente, sean o no del catálogo.',
  },
  {
    id: 'blaster-recu',
    label: 'Blaster Recu',
    canal: 'Blaster',
    headers: ['ENDRESULTDESC', 'ENDESULTDESC', 'TIPIFICACION', 'RESULTADO'],
    onlyUppercase: true,
    agentValue: 'Normal clearing',
    interesadoValues: [],
    lowercaseValues: ['Normal clearing'],
    interesadoSource: 'mayusculas',
    hint:
      'Recu ya hizo el cambio, y aquí las dos cuentas son cosas distintas: ' +
      'pasó agente **solo** el «Normal clearing», e interesado es toda ' +
      'tipificación en MAYÚSCULAS de «endresultdesc», esté o no en el ' +
      'catálogo. Por eso los interesados aquí no son una parte de los que ' +
      'pasaron agente: son dos grupos aparte. Lo demás en minúsculas, lo ' +
      'vacío y el «(en blanco)» quedan fuera.',
  },
  {
    id: 'blaster-out',
    label: 'Blaster Out',
    canal: 'Blaster',
    headers: ['FUNCSKILL', 'ENDRESULTDESC', 'ENDESULTDESC'],
    // Aquí no hay tipificación de asesor: la columna trae el desenlace de la
    // llamada —«No Contesta», «Ocupado», «Normal Clearing»— con las
    // mayúsculas mezcladas. Filtrar por mayúsculas se llevaría media base
    onlyUppercase: false,
    agentValue: 'NORMAL CLEARING',
    interesadoValues: ['FUNC_SKILL'],
    lowercaseValues: [],
    interesadoSource: 'catalogo',
    hint:
      'Out no ha cambiado y sigue como siempre: el interesado es el de ' +
      '«FUNC_SKILL» —el que la marcadora derivó a un skill—, que va en rojo, ' +
      'y pasó agente el de «NORMAL CLEARING». Aquí el catálogo no encaja con ' +
      'nada y no hay filtro de mayúsculas: la columna trae el desenlace de la ' +
      'llamada, no la tipificación del asesor.',
  },
]

/** Nombres con los que viene la columna que clasifica, según el canal */
export const TIPIFICACION_HEADERS = CHANNELS[0].headers

/** Posición de la primera columna cuyo encabezado esté en la lista, o -1 */
export function findColumnByName(headers: unknown[], names: string[]) {
  const wanted = new Set(names.map(headerKeyOf))

  return headers.findIndex((header) => wanted.has(headerKeyOf(header)))
}

/**
 * La columna que se cuenta en el resumen: `CVAON` si está, si no `NUMERO1`.
 * Devuelve -1 cuando no está ninguna, y entonces se cuentan las filas.
 */
export function findValueColumn(headers: unknown[]) {
  for (const names of VALUE_HEADERS) {
    const column = findColumnByName(headers, names)

    if (column >= 0) return column
  }

  return -1
}

/**
 * Puntúa cada columna del archivo contra el catálogo.
 *
 * El nombre no basta —cada exportador la llama distinto— así que se mira el
 * contenido: la que traiga tipificaciones del catálogo es la que es.
 */
export function scoreColumns(
  data: SheetData,
  catalog: CatalogEntry[],
): ColumnMatch[] {
  const keys = new Set(catalog.map((entry) => entry.key))

  const width = data.rows.reduce(
    (max, row) => Math.max(max, row.length),
    data.headers.length,
  )

  const matches: ColumnMatch[] = []

  for (let column = 0; column < width; column += 1) {
    const values = new Set<string>()
    let filled = 0
    let matched = 0

    for (const row of data.rows) {
      const key = normalize(row[column])

      if (!key) continue

      filled += 1
      values.add(key)

      if (keys.has(key)) matched += 1
    }

    matches.push({
      column,
      header: columnName(data.headers, column),
      filled,
      matched,
      score: filled === 0 ? 0 : matched / filled,
      distinct: values.size,
    })
  }

  return matches
}

/**
 * La columna de tipificaciones.
 *
 * Primero por nombre: si el canal espera una `endresultdesc` y está, es esa,
 * aunque ese día ninguno de sus valores esté en el catálogo. Si no, la que
 * más filas tenga dentro del catálogo.
 *
 * Se exige que al menos una parte encaje: un archivo cuyo mejor puntaje sea
 * casi cero no trae tipificaciones, y es mejor decirlo que elegir al azar.
 */
const MIN_SCORE = 0.2

export function findTipificacionColumn(
  matches: ColumnMatch[],
  headers: unknown[],
  names: string[] = TIPIFICACION_HEADERS,
) {
  const byName = findColumnByName(headers, names)

  if (byName >= 0) return byName

  const best = matches.reduce<ColumnMatch | null>((top, match) => {
    if (match.matched === 0) return top

    return !top || match.matched > top.matched ? match : top
  }, null)

  return best && best.score >= MIN_SCORE ? best.column : -1
}

/** Cuántas filas trae cada tipificación de un archivo */
export interface TipificacionCount {
  /** Tal como aparece en el archivo, o en el catálogo si viene de allá */
  label: string
  key: string
  rows: number
  /** false cuando el archivo trae una tipificación que el catálogo no lista */
  inCatalog: boolean
}

/**
 * Cuenta las tipificaciones de una columna.
 *
 * Salen todas las del catálogo —también las que no aparecieron, en cero, que
 * es la mitad de la comparación— y detrás las que el archivo trae de más.
 */
export function countTipificaciones(
  data: SheetData,
  column: number,
  catalog: CatalogEntry[],
): TipificacionCount[] {
  const counts = new Map<string, { label: string; rows: number }>()

  for (const row of data.rows) {
    const key = normalize(row[column])

    if (!key) continue

    const known = counts.get(key)

    if (known) {
      known.rows += 1
      continue
    }

    counts.set(key, { label: String(row[column]).trim(), rows: 1 })
  }

  const fromCatalog = catalog.map((entry) => ({
    label: entry.label,
    key: entry.key,
    rows: counts.get(entry.key)?.rows ?? 0,
    inCatalog: true,
  }))

  const known = new Set(catalog.map((entry) => entry.key))

  const extras = [...counts.entries()]
    .filter(([key]) => !known.has(key))
    .map(([key, value]) => ({
      label: value.label,
      key,
      rows: value.rows,
      inCatalog: false,
    }))
    .sort((a, b) => b.rows - a.rows)

  return [...fromCatalog, ...extras]
}

/** Cuántas filas del archivo quedaron sin tipificar */
export function countEmpty(data: SheetData, column: number) {
  return data.rows.filter((row) => !normalize(row[column])).length
}

/**
 * Qué filas de un archivo son interesados.
 *
 * Interesado es la fila cuya tipificación coincide con una del catálogo —el
 * «duplicado» entre las dos listas—, que son todas CONTACTOS_EFECTIVOS: alguien
 * contestó y quedó tipificado, o sea que pasó por un agente.
 */
export function markInteresados(
  data: SheetData,
  column: number,
  catalog: CatalogEntry[],
): boolean[] {
  if (column < 0) return data.rows.map(() => false)

  const keys = new Set(catalog.map((entry) => entry.key))

  return data.rows.map((row) => keys.has(normalize(row[column])))
}

/** Una fila del resumen: una tipificación con su cantidad */
export interface SummaryRow {
  label: string
  key: string
  /** Lo que cuenta la dinámica: cuántos CVAON (o NUMERO1) trae */
  count: number
  /** Filas del documento con esa tipificación, tenga o no valor */
  rows: number
  inCatalog: boolean
}

/**
 * El resumen que va en la segunda hoja, que es la tabla dinámica: la
 * tipificación en las filas y en los valores la cuenta de `CVAON` —o de
 * `NUMERO1` si el archivo no trae `CVAON`—.
 *
 * Contar el valor y no las filas es lo que hace Excel al arrastrar un campo a
 * «Valores»: una fila sin CVAON no suma, igual que en la dinámica.
 *
 * Salen en el orden del catálogo y detrás las que no están en él, de mayor a
 * menor. Las que no aparecieron se omiten: el resumen es del documento, no del
 * catálogo.
 */
export function buildSummary(
  entries: { tipificacion: unknown; value: unknown }[],
  catalog: CatalogEntry[],
): SummaryRow[] {
  const counts = new Map<
    string,
    { label: string; count: number; rows: number }
  >()

  for (const entry of entries) {
    const key = normalize(entry.tipificacion)

    if (!key) continue

    const known = counts.get(key) ?? {
      label: String(entry.tipificacion).trim(),
      count: 0,
      rows: 0,
    }

    known.rows += 1

    // Solo cuenta si la celda de valor trae algo, como en la dinámica
    if (normalize(entry.value)) known.count += 1

    counts.set(key, known)
  }

  const known = new Set(catalog.map((entry) => entry.key))

  const fromCatalog = catalog
    .filter((entry) => counts.has(entry.key))
    .map((entry) => ({
      label: entry.label,
      key: entry.key,
      count: counts.get(entry.key)?.count ?? 0,
      rows: counts.get(entry.key)?.rows ?? 0,
      inCatalog: true,
    }))

  const extras = [...counts.entries()]
    .filter(([key]) => !known.has(key))
    .map(([key, value]) => ({
      label: value.label,
      key,
      count: value.count,
      rows: value.rows,
      inCatalog: false,
    }))
    .sort((a, b) => b.count - a.count)

  return [...fromCatalog, ...extras]
}
