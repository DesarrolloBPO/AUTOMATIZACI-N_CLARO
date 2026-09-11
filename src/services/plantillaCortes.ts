/**
 * El Excel del corte: la planilla de la operación con la gestión de OCM puesta.
 *
 * La planilla no se rehace, se **llena**. Es un libro con varias hojas, tres
 * tablas dinámicas, una segmentación, formatos y —lo importante— tres columnas
 * de fórmulas que resuelven el nombre del asesor, su campaña y el embudo
 * mirando otro archivo. Rehacer todo eso desde cero sería perderlo; aquí se
 * abre el .xlsx, se cambian las filas de datos y se deja lo demás intacto.
 *
 * Un .xlsx es un zip de XML, así que el trabajo es exactamente ese:
 *
 *   worksheets/sheetN.xml         las filas de «LLAMADAS POR SKILL»
 *   pivotCache/…Definition1.xml   el rango del que leen las tres dinámicas
 *   calcChain.xml                 el orden en que Excel recalcula: se quita
 *
 * ## Las columnas amarillas
 *
 * Las tres últimas —ASESOR, CAMPAÑA y EMBUDO— son fórmulas y no se tocan: se
 * copia la de la primera fila de datos de la propia planilla y se repite hacia
 * abajo, corriendo solo las referencias relativas. Así, si algún día cambian la
 * fórmula, esto sigue sirviendo sin tocar código.
 *
 * ## Por qué las dinámicas quedan bien
 *
 * Las tres leen de un mismo caché, que es una copia de los datos guardada
 * dentro del archivo. Se apunta ese caché al rango nuevo y se marca
 * `refreshOnLoad`: Excel lo rehace al abrir el libro y las tres dinámicas salen
 * con la gestión del corte, sin que nadie toque «Actualizar».
 */

/** La hoja donde van los datos, como la nombró la operación */
export const HOJA_DATOS = 'LLAMADAS POR SKILL'

/** Una fila del corte, con los nombres de columna de la planilla */
export interface FilaCorte {
  hora: number
  agent: string
  fecha: string
  typecall: string
  skill: string
  result: number
  resultdesc: string
  timering: number
  timecall: number
  timeacw: number
  /**
   * Lo que resuelven las columnas con fórmula —ASESOR, CAMPAÑA, EMBUDO—,
   * puesto por su nombre de encabezado en minúsculas.
   *
   * La fórmula se escribe igual; esto es solo el valor que se deja guardado
   * junto a ella. Hace falta porque Excel rehace las dinámicas **al abrir el
   * libro**, y si en ese momento todavía no ha calculado las fórmulas, esas
   * tres columnas llegarían vacías a la dinámica y las tablas saldrían con
   * todo «(en blanco)». Con el valor puesto, la dinámica sale bien haya
   * calculado o no.
   */
  [columna: string]: string | number | undefined
}

/** Escapa lo que XML no admite dentro de un texto o un atributo */
function escape(value: string) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    // Los caracteres de control no son válidos en XML y las notas los traen
    .replace(/(?![\t\n\r])\p{Cc}/gu, '')
}

/** Convierte A en 0, Z en 25, AA en 26… */
function columnIndex(letter: string) {
  let value = 0

  for (const char of letter) {
    value = value * 26 + (char.charCodeAt(0) - 64)
  }

  return value - 1
}

/** El texto de una celda `<c>`, resolviendo la tabla de cadenas compartidas */
function cellText(cell: string, shared: string[]) {
  if (/t="inlineStr"/.test(cell)) {
    return [...cell.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)]
      .map((match) => match[1])
      .join('')
  }

  const value = /<v>([\s\S]*?)<\/v>/.exec(cell)?.[1] ?? ''

  if (/t="s"/.test(cell)) return shared[Number(value)] ?? ''

  return value
}

/** Las cadenas compartidas del libro, en orden */
function readSharedStrings(xml: string | null) {
  if (!xml) return []

  return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((match) =>
    [...match[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)]
      .map((inner) => inner[1])
      .join(''),
  )
}

/** Las filas de una hoja, cada una con su número y su XML interno */
function readRows(sheet: string) {
  const sheetData = /<sheetData\/?>([\s\S]*?)<\/sheetData>/.exec(sheet)

  if (!sheetData) return []

  return [...sheetData[1].matchAll(/<row [^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g)].map(
    (match) => ({ number: Number(match[1]), body: match[2] }),
  )
}

/** Las celdas de una fila, por letra de columna */
function readCells(body: string) {
  const cells = new Map<string, string>()

  for (const match of body.matchAll(/<c r="([A-Z]+)\d+"[\s\S]*?(?:\/>|<\/c>)/g)) {
    cells.set(match[1], match[0])
  }

  return cells
}

/**
 * Corre las referencias de una fórmula a otra fila.
 *
 * Solo las relativas: `B2` pasa a `B57`, pero `$H$2:$H$200` se queda como
 * está, que es justo lo que hace Excel al arrastrar una fórmula hacia abajo.
 */
function moverFormula(formula: string, desde: number, hasta: number) {
  return formula.replace(
    /(\$?)([A-Z]{1,3})(\$?)(\d+)/g,
    (todo, colAbs: string, col: string, filaAbs: string, fila: string) =>
      filaAbs || Number(fila) !== desde
        ? todo
        : `${colAbs}${col}${filaAbs}${hasta}`,
  )
}

/** Una celda de texto, escrita en el propio archivo y no en la tabla compartida */
function celdaTexto(ref: string, value: string, style: string) {
  return `<c r="${ref}"${style} t="inlineStr"><is><t xml:space="preserve">${escape(
    value,
  )}</t></is></c>`
}

/** Una celda de número */
function celdaNumero(ref: string, value: number, style: string) {
  return `<c r="${ref}"${style}><v>${value}</v></c>`
}

/**
 * Cómo se escribe cada columna de datos, sacado de la fila modelo.
 *
 * La planilla manda: la columna se busca **por su encabezado**, no por su
 * letra. Si alguien mueve una columna de sitio, esto sigue poniendo cada dato
 * donde va.
 */
interface Columna {
  letra: string
  /** El encabezado, en minúsculas, para casar con los campos de OCM */
  campo: string
  /** La fórmula de la fila modelo, si la columna es calculada */
  formula: string | null
  /** El atributo de estilo de la fila modelo, para que las filas salgan iguales */
  style: string
}

/** El estilo (`s="12"`) de una celda, como atributo listo para pegar */
function styleOf(cell: string | undefined) {
  const match = cell ? / s="(\d+)"/.exec(cell) : null

  return match ? ` s="${match[1]}"` : ''
}

/** La fórmula de una celda, sin su valor cacheado */
function formulaOf(cell: string | undefined) {
  const match = cell ? /<f[^>]*>([\s\S]*?)<\/f>/.exec(cell) : null

  return match ? match[1] : null
}

/** Los campos que trae cada fila del corte, tal como los nombra la planilla */
const CAMPOS: (keyof FilaCorte)[] = [
  'hora',
  'agent',
  'fecha',
  'typecall',
  'skill',
  'result',
  'resultdesc',
  'timering',
  'timecall',
  'timeacw',
]

/**
 * Los que van como número; el resto va como texto.
 *
 * `agent` entra aquí porque la cédula **tiene que ser un número**: la columna
 * ASESOR la busca con XLOOKUP contra la lista de la operación, donde está
 * guardada como número, y Excel no cruza un texto con un número. Escribirla
 * como texto devolvía #N/D en cada fila, y con ella el nombre del asesor.
 */
const NUMERICOS = new Set<keyof FilaCorte>([
  'hora',
  'agent',
  'result',
  'timering',
  'timecall',
  'timeacw',
])

export interface Plantilla {
  /** El .xlsx entero, tal como llegó */
  buffer: ArrayBuffer
  /** Cómo se llama, para decirlo en pantalla */
  name: string
}

/* ------------------------------------------------------------------ *
 * El caché de las dinámicas
 * ------------------------------------------------------------------ */

/**
 * Una dinámica no lee de la hoja: lee de una copia de los datos guardada
 * dentro del archivo, el «caché». Eso son tres piezas que tienen que cuadrar
 * entre sí:
 *
 *   cacheDefinition  qué campos hay y, de los que se usan para agrupar, la
 *                    lista de sus valores distintos (`sharedItems`)
 *   cacheRecords     una fila por registro, apuntando a esa lista por posición
 *   pivotTable       qué valores de cada campo están marcados en el filtro
 *
 * Aquí se rehacen las tres con la gestión del corte. Se podría dejar que lo
 * hiciera Excel al abrir —para eso está `refreshOnLoad`—, pero **no siempre
 * llega a hacerlo**: un archivo recién descargado abre en Vista protegida, y
 * ahí Excel no refresca nada ni calcula ninguna fórmula, así que las dinámicas
 * se ven sin los datos. Construyéndolo aquí, los datos ya están dentro y las
 * tablas salen llenas se refresque o no.
 *
 * Por eso también las columnas amarillas —ASESOR, CAMPAÑA y EMBUDO— entran al
 * caché con su valor ya resuelto: sus fórmulas miran otro archivo y en Vista
 * protegida no se calculan, pero la dinámica las necesita para agrupar.
 */

/** Un valor del caché, ya listo para escribir */
type Valor = string | number | null

/** Cómo queda un campo del caché tras mirar los datos del corte */
interface CampoCache {
  nombre: string
  /** Los valores distintos, cuando el campo agrupa; vacío si van sueltos */
  compartidos: Valor[]
  /** El valor de cada fila: posición en `compartidos`, o el valor suelto */
  valores: Valor[]
}

/** Un valor tal como se escribe dentro del caché */
function valorXml(valor: Valor) {
  if (valor === null || valor === '') return '<m/>'

  return typeof valor === 'number'
    ? `<n v="${valor}"/>`
    : `<s v="${escape(String(valor))}"/>`
}

/**
 * Prepara los campos del caché a partir de las filas del corte.
 *
 * `compartidos` se llena solo para los campos que la planilla ya tenía
 * compartidos —los que sus dinámicas usan en filas, columnas o filtros—, que
 * son los únicos que necesitan lista de valores.
 */
function camposDeCache(
  definicion: string,
  filas: FilaCorte[],
): CampoCache[] {
  const campos: CampoCache[] = []

  for (const match of definicion.matchAll(
    /<cacheField name="([^"]*)"[^>]*>([\s\S]*?)<\/cacheField>/g,
  )) {
    const nombre = match[1]
    const clave = nombre.trim().toLowerCase()
    const agrupa = /<sharedItems[^>]*\bcount="\d+"/.test(match[2])

    const compartidos: Valor[] = []
    const indices = new Map<string, number>()

    const valores = filas.map((fila) => {
      const bruto = fila[clave]
      const valor: Valor =
        bruto === undefined || bruto === '' ? null : (bruto as Valor)

      if (!agrupa) return valor
      if (valor === null) return null

      const llave = `${typeof valor} ${valor}`
      let indice = indices.get(llave)

      if (indice === undefined) {
        indice = compartidos.length
        indices.set(llave, indice)
        compartidos.push(valor)
      }

      return indice
    })

    campos.push({ nombre, compartidos: agrupa ? compartidos : [], valores })
  }

  return campos
}

/**
 * Lo que Excel quiere saber de una lista antes de leerla.
 *
 * No le basta con los valores: cada `sharedItems` declara de antemano qué hay
 * dentro —si son números, si además hay texto, entre qué mínimo y qué máximo—
 * y al abrir compara esa declaración contra los registros. Una lista sin
 * atributos se lee como «solo texto», así que un `<n>` en los registros la
 * contradice y el archivo sale pidiendo reparación. Por eso se calculan sobre
 * los datos del corte y no se copian de la planilla, que describía los suyos.
 */
function tiposDeSharedItems(valores: Valor[], hayVacios: boolean) {
  const numeros = valores.filter((valor): valor is number => typeof valor === 'number')
  const hayTexto = valores.some((valor) => typeof valor === 'string')
  const atributos: string[] = []

  if (hayVacios) atributos.push('containsBlank="1"')

  if (numeros.length && hayTexto) {
    atributos.push('containsMixedTypes="1"')
  } else if (numeros.length) {
    atributos.push('containsSemiMixedTypes="0"', 'containsString="0"')
  }

  if (numeros.length) {
    atributos.push('containsNumber="1"')

    if (numeros.every(Number.isInteger)) atributos.push('containsInteger="1"')

    // Un reduce y no Math.min(...numeros): son una línea por gestión del día
    let minimo = numeros[0]
    let maximo = numeros[0]

    for (const numero of numeros) {
      if (numero < minimo) minimo = numero
      if (numero > maximo) maximo = numero
    }

    atributos.push(`minValue="${minimo}"`, `maxValue="${maximo}"`)
  }

  return atributos.join(' ')
}

/** La definición del caché con las listas de valores del corte */
function definicionConCorte(
  definicion: string,
  campos: CampoCache[],
  filas: number,
  rango: string,
) {
  let indice = 0

  const conCampos = definicion.replace(
    /(<cacheField name="[^"]*"[^>]*>)([\s\S]*?)(<\/cacheField>)/g,
    (_todo, apertura: string, _cuerpo: string, cierre: string) => {
      const campo = campos[indice]
      indice += 1

      if (!campo) return `${apertura}<sharedItems/>${cierre}`

      const tipos = tiposDeSharedItems(
        campo.compartidos.length ? campo.compartidos : campo.valores,
        campo.valores.some((valor) => valor === null),
      )

      const items = campo.compartidos.length
        ? `<sharedItems ${tipos ? `${tipos} ` : ''}count="${campo.compartidos.length}">` +
          campo.compartidos.map(valorXml).join('') +
          '</sharedItems>'
        : `<sharedItems${tipos ? ` ${tipos}` : ''}/>`

      return `${apertura}${items}${cierre}`
    },
  )

  return conCampos
    .replace(/<worksheetSource [^/]*\/>/, `<worksheetSource ref="${rango}" ${
      /sheet="[^"]*"/.exec(definicion)?.[0] ?? ''
    }/>`)
    .replace(/ recordCount="\d+"/, ` recordCount="${filas}"`)
    .replace(/<pivotCacheDefinition /, '<pivotCacheDefinition refreshOnLoad="1" ')
}

/** Los registros del caché: una fila por gestión */
function registrosXml(campos: CampoCache[], filas: number) {
  const partes = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ',
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
    `count="${filas}">`,
  ]

  for (let fila = 0; fila < filas; fila += 1) {
    partes.push('<r>')

    for (const campo of campos) {
      const valor = campo.valores[fila]

      partes.push(
        campo.compartidos.length
          ? valor === null
            ? '<m/>'
            : `<x v="${valor}"/>`
          : valorXml(valor ?? null),
      )
    }

    partes.push('</r>')
  }

  partes.push('</pivotCacheRecords>')

  return partes.join('')
}

/**
 * Los filtros que la operación deja puestos en dos de las tres dinámicas.
 *
 * No son de un día concreto, son parte del informe: una tabla mira **solo los
 * interesados** y la otra **solo lo de cobertura**. Venían guardados en la
 * planilla como valores desmarcados, pero eso se guarda por posición dentro de
 * la lista del caché, y al cambiar los datos las posiciones ya no son las
 * mismas: por eso se vuelven a poner aquí, por valor.
 *
 * La tercera —la de la hoja de datos— va sin filtro: lo que traía era una
 * selección de cuatro asesores de aquel día, no una regla.
 */
const FILTROS: { dinamica: string; campo: string; deja: RegExp }[] = [
  { dinamica: 'TablaDinámica4', campo: 'EMBUDO', deja: /^\s*interesado\s*$/i },
  { dinamica: 'TablaDinámica5', campo: 'resultdesc', deja: /cobertura/i },
]

/**
 * Deja una dinámica lista para los datos del corte.
 *
 * Hace dos cosas. Rehace **qué valores están marcados** en cada campo, que van
 * por posición en la lista del caché y con datos nuevos apuntarían a cualquier
 * cosa; y **borra el dibujo guardado** de la tabla —`rowItems` y `colItems`,
 * la retícula de filas y columnas tal como quedó la última vez—, que también
 * va por posición: con menos valores que la última vez, apunta fuera de la
 * lista. Sin ese dibujo, Excel lo rehace al abrir, que es lo que tiene que
 * pasar de todas formas.
 */
function dinamicaConCorte(tabla: string, campos: CampoCache[]) {
  const nombre = /<pivotTableDefinition[^>]*\sname="([^"]*)"/.exec(tabla)?.[1] ?? ''
  const filtro = FILTROS.find((regla) => regla.dinamica === nombre)

  let indice = 0

  const conItems = tabla.replace(
    // El `(?=[ />])` evita que enganche también al contenedor <pivotFields>
    /<pivotField(?=[ />])([^>]*?)(\/>|>[\s\S]*?<\/pivotField>)/g,
    (todo, atributos: string, resto: string) => {
      const campo = campos[indice]
      indice += 1

      // Un campo sin lista de valores se queda como está
      if (!campo || !resto.includes('<items') || !campo.compartidos.length) {
        return todo
      }

      const marcados =
        filtro && filtro.campo === campo.nombre
          ? campo.compartidos.map((valor) => filtro.deja.test(String(valor)))
          : campo.compartidos.map(() => true)

      /**
       * Si el filtro no deja nada, se muestra todo.
       *
       * Pasa el día que no hubo ni un interesado o ni una gestión de
       * cobertura. Una tabla con todos los valores desmarcados no es algo que
       * Excel sepa manejar, y vale más que se vea de más —y se note— a que el
       * archivo salga en un estado que hay que reparar.
       */
      const alguno = marcados.some(Boolean)

      const items =
        `<items count="${campo.compartidos.length + 1}">` +
        campo.compartidos
          .map((_, i) =>
            !alguno || marcados[i] ? `<item x="${i}"/>` : `<item h="1" x="${i}"/>`,
          )
          .join('') +
        '<item t="default"/></items>'

      return `<pivotField${atributos}>${items}</pivotField>`
    },
  )

  return conItems
    .replace(/<rowItems[^>]*>[\s\S]*?<\/rowItems>/, '')
    .replace(/<colItems[^>]*>[\s\S]*?<\/colItems>/, '')
}

/**
 * La segmentación de datos, que también apunta al caché por posición.
 *
 * Es el recuadro de campañas que hay sobre la hoja. Guarda su propia lista de
 * valores marcados, y si el caché pasa a tener otra cantidad —hoy salieron
 * seis campañas donde antes había cinco— deja de cuadrar y Excel pide reparar
 * el archivo. Se rehace con los valores del corte, todos marcados.
 */
function segmentacionConCorte(slicer: string, campos: CampoCache[]) {
  const fuente = /sourceName="([^"]*)"/.exec(slicer)?.[1]
  const campo = campos.find((uno) => uno.nombre === fuente)

  if (!campo || !campo.compartidos.length) return slicer

  const items =
    `<items count="${campo.compartidos.length}">` +
    campo.compartidos.map((_, i) => `<i x="${i}" s="1"/>`).join('') +
    '</items>'

  return slicer.replace(/<items count="\d+">[\s\S]*?<\/items>/, items)
}

/* ------------------------------------------------------------------ *
 * Las hojas que se añaden a la planilla
 * ------------------------------------------------------------------ */

/** Una celda de una hoja añadida */
export interface CeldaHoja {
  /** null deja la celda vacía */
  valor: string | number | null
  /** Va con el estilo del encabezado de la hoja de datos */
  encabezado?: boolean
}

/**
 * Una hoja que la planilla no trae y se agrega al final del libro.
 *
 * Es una cuadrícula y ya: sin fórmulas y sin dinámicas. Sirve para llevar al
 * Excel algo que ya está calculado —los bloques de asesores, por ejemplo— sin
 * tocar nada de lo que la planilla tiene hecho.
 */
export interface HojaExtra {
  /** Cómo se llama la pestaña; si ya existe una así, se reescribe */
  nombre: string
  filas: CeldaHoja[][]
  /** Ancho de cada columna, en caracteres; las que falten van al ancho normal */
  anchos?: number[]
}

/** Convierte 0 en A, 25 en Z, 26 en AA */
function columnLetter(indice: number) {
  let letra = ''
  let resto = indice

  while (resto >= 0) {
    letra = String.fromCharCode(65 + (resto % 26)) + letra
    resto = Math.floor(resto / 26) - 1
  }

  return letra
}

/** Los anchos de columna de una hoja añadida */
function anchosXml(anchos: number[] | undefined) {
  const cols = (anchos ?? [])
    .map((ancho, indice) =>
      ancho
        ? `<col min="${indice + 1}" max="${indice + 1}" width="${ancho}" customWidth="1"/>`
        : '',
    )
    .join('')

  return cols ? `<cols>${cols}</cols>` : ''
}

/**
 * El XML de una hoja añadida.
 *
 * Va con un solo estilo —el del encabezado de la hoja de datos— porque es lo
 * único que hace falta para que se lea como parte de la planilla y no como una
 * hoja pegada de otro lado. El orden de los elementos no es negociable: Excel
 * quiere dimension, vistas, formato, columnas y luego los datos.
 */
function hojaExtraXml(hoja: HojaExtra, estiloEncabezado: string) {
  const ancho = Math.max(1, ...hoja.filas.map((fila) => fila.length))

  const filas = hoja.filas.map((fila, numero) => {
    const celdas = fila
      .map((celda, columna) => {
        if (celda.valor === null || celda.valor === '') return ''

        const ref = `${columnLetter(columna)}${numero + 1}`
        const estilo = celda.encabezado ? estiloEncabezado : ''

        return typeof celda.valor === 'number'
          ? celdaNumero(ref, celda.valor, estilo)
          : celdaTexto(ref, String(celda.valor), estilo)
      })
      .join('')

    return `<row r="${numero + 1}">${celdas}</row>`
  })

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<dimension ref="A1:${columnLetter(ancho - 1)}${Math.max(hoja.filas.length, 1)}"/>` +
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    anchosXml(hoja.anchos) +
    `<sheetData>${filas.join('')}</sheetData>` +
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
    '</worksheet>'
  )
}

/**
 * El resultado de llenar la planilla, con lo que hace falta saber para avisar
 * de lo que no cuadró.
 */
export interface Llenado {
  blob: Blob
  filas: number
  /** Columnas de la planilla que no se pudieron llenar porque no se reconocieron */
  sinDato: string[]
}

/**
 * Pone las filas del corte en la planilla y devuelve el .xlsx listo.
 *
 * Todo lo que no sean las filas de datos se queda como está: las otras hojas,
 * los formatos, la segmentación y las tres dinámicas. Lo que venga en `extras`
 * se agrega como hojas nuevas al final, sin tocar las que ya están.
 */
export async function llenarPlantilla(
  plantilla: ArrayBuffer,
  filas: FilaCorte[],
  extras: HojaExtra[] = [],
): Promise<Llenado> {
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(plantilla)

  const leer = async (path: string) => {
    const file = zip.file(path)

    return file ? await file.async('string') : null
  }

  const workbook = await leer('xl/workbook.xml')
  const workbookRels = await leer('xl/_rels/workbook.xml.rels')

  if (!workbook || !workbookRels) {
    throw new Error('El archivo no parece un Excel: no tiene libro adentro.')
  }

  /* --- Dar con la hoja de datos, por su nombre --- */

  const hoja = [
    ...workbook.matchAll(/<sheet name="([^"]*)"[^>]*r:id="(rId\d+)"[^>]*\/>/g),
  ].find(
    (match) =>
      match[1].localeCompare(HOJA_DATOS, 'es', { sensitivity: 'base' }) === 0,
  )

  if (!hoja) {
    throw new Error(
      `La planilla no tiene la hoja «${HOJA_DATOS}», que es donde van los datos.`,
    )
  }

  const target = new RegExp(
    `Id="${hoja[2]}"[^>]*Target="([^"]+)"`,
  ).exec(workbookRels)?.[1]

  if (!target) throw new Error(`No se encontró la hoja «${hoja[1]}» dentro del archivo.`)

  const hojaPath = `xl/${target.replace(/^\/?xl\//, '')}`
  const sheet = await leer(hojaPath)

  if (!sheet) throw new Error(`No se pudo leer la hoja «${hoja[1]}».`)

  const shared = readSharedStrings(await leer('xl/sharedStrings.xml'))

  /* --- Leer el encabezado y la fila modelo --- */

  const rows = readRows(sheet)
  const encabezado = rows.find((row) => row.number === 1)

  if (!encabezado) {
    throw new Error(`La hoja «${hoja[1]}» no tiene encabezados.`)
  }

  const modelo = rows.find((row) => row.number === 2)
  const celdasModelo = modelo ? readCells(modelo.body) : new Map<string, string>()

  /**
   * La tabla es el bloque de encabezados que empieza en A y sigue sin huecos.
   *
   * En esta misma hoja, más a la derecha, vive una de las dinámicas, y sus
   * celdas también tienen texto en la fila 1 («Cuenta de ASESOR», «Etiquetas de
   * columna»). El hueco de columnas vacías que hay en medio es lo que las
   * separa de la tabla, y es lo que se usa para saber dónde termina.
   */
  const cabeceras = [...readCells(encabezado.body)]
    .map(([letra, cell]) => ({
      letra,
      indice: columnIndex(letra),
      campo: cellText(cell, shared).trim().toLowerCase(),
    }))
    .sort((a, b) => a.indice - b.indice)

  const columnas: Columna[] = []
  const sinDato: string[] = []

  for (const [posicion, cabecera] of cabeceras.entries()) {
    // El primer hueco cierra la tabla: lo de más allá no son datos
    if (cabecera.indice !== posicion || !cabecera.campo) break

    const modeloCelda = celdasModelo.get(cabecera.letra)
    const formula = formulaOf(modeloCelda)

    // Una columna que ni es de OCM ni tiene fórmula queda vacía, y hay que
    // decirlo: es una columna de la planilla que esto no sabe llenar
    if (!formula && !CAMPOS.includes(cabecera.campo as keyof FilaCorte)) {
      sinDato.push(cabecera.campo)
    }

    columnas.push({
      letra: cabecera.letra,
      campo: cabecera.campo,
      formula,
      style: styleOf(modeloCelda),
    })
  }

  if (columnas.length === 0) {
    throw new Error(
      `La hoja «${hoja[1]}» no tiene columnas de datos donde poner la gestión.`,
    )
  }

  const ultima = columnIndex(columnas[columnas.length - 1].letra)
  const letraUltima = columnas[columnas.length - 1].letra

  /* --- Armar las filas nuevas --- */

  /**
   * Las celdas que hay que conservar: las que están fuera de la tabla.
   *
   * En esta hoja vive también una de las dinámicas, en las columnas de la
   * derecha. Sus celdas son parte de la hoja y no de los datos, así que se
   * copian tal cual: Excel las repinta al refrescar.
   */
  const fuera = new Map<number, string>()

  for (const row of rows) {
    if (row.number === 1) continue

    const resto = [...readCells(row.body)]
      .filter(([letra]) => columnIndex(letra) > ultima)
      .map(([, cell]) => cell)
      .join('')

    if (resto) fuera.set(row.number, resto)
  }

  const ultimaConservada = Math.max(0, ...fuera.keys())
  const hasta = Math.max(filas.length + 1, ultimaConservada)

  const nuevas: string[] = [`<row r="1">${encabezado.body}</row>`]

  for (let numero = 2; numero <= hasta; numero += 1) {
    const fila = filas[numero - 2]
    const celdas: string[] = []

    if (fila) {
      for (const columna of columnas) {
        const ref = `${columna.letra}${numero}`

        if (columna.formula) {
          // La fórmula va siempre; el valor, cuando se sabe (ver FilaCorte).
          // Una fórmula de texto se marca con t="str", que es como Excel
          // guarda el resultado de un XLOOKUP
          const resuelto = fila[columna.campo]
          const conValor = resuelto !== undefined && resuelto !== ''

          celdas.push(
            `<c r="${ref}"${columna.style}${
              conValor && typeof resuelto === 'string' ? ' t="str"' : ''
            }><f>${escape(moverFormula(columna.formula, 2, numero))}</f>${
              conValor ? `<v>${escape(String(resuelto))}</v>` : ''
            }</c>`,
          )

          continue
        }

        const campo = columna.campo as keyof FilaCorte
        const value = fila[campo]

        if (value === undefined || value === null || value === '') continue

        // Un número que no lo es —una cédula rara— se escribe como texto
        // antes que dejar un NaN en la celda
        const comoNumero = NUMERICOS.has(campo) ? Number(value) : Number.NaN

        celdas.push(
          Number.isFinite(comoNumero)
            ? celdaNumero(ref, comoNumero, columna.style)
            : celdaTexto(ref, String(value), columna.style),
        )
      }
    }

    const resto = fuera.get(numero) ?? ''

    if (celdas.length || resto) {
      nuevas.push(`<row r="${numero}">${celdas.join('')}${resto}</row>`)
    }
  }

  /* --- Volver a escribir la hoja --- */

  const anchoHoja = /<dimension ref="A1:([A-Z]+)\d+"/.exec(sheet)?.[1] ?? letraUltima

  let hojaNueva = sheet
    .replace(/<sheetData\/>|<sheetData>[\s\S]*?<\/sheetData>/, () =>
      `<sheetData>${nuevas.join('')}</sheetData>`,
    )
    .replace(
      /<dimension ref="[^"]*"\/>/,
      `<dimension ref="A1:${anchoHoja}${Math.max(hasta, 1)}"/>`,
    )

  // El autofiltro guardado apunta al final de los datos de antes
  hojaNueva = hojaNueva.replace(
    /<autoFilter ref="[^"]*"/,
    `<autoFilter ref="A1:${letraUltima}${filas.length + 1}"`,
  )

  zip.file(hojaPath, hojaNueva)

  /* --- El rango del que leen las dinámicas --- */

  const rango = `A1:${letraUltima}${filas.length + 1}`

  /** Los cachés que leen de la hoja de datos; sus dinámicas son las del corte */
  const cachesDelCorte = new Set<string>()

  /** Los campos del caché con los datos del corte, para rehacer las dinámicas */
  let campos: CampoCache[] = []

  for (const file of zip.file(/xl\/pivotCache\/pivotCacheDefinition\d+\.xml/)) {
    const definicion = await file.async('string')
    const fuente = /<worksheetSource ([^/]*)\/>/.exec(definicion)

    if (!fuente || !new RegExp(`sheet="${hoja[1]}"`).test(fuente[1])) continue

    cachesDelCorte.add(file.name.replace('xl/', ''))

    campos = camposDeCache(definicion, filas)

    zip.file(file.name, definicionConCorte(definicion, campos, filas.length, rango))

    // La copia de los datos, rehecha con la gestión del corte
    const numero = /Definition(\d+)\.xml/.exec(file.name)?.[1]
    const registros = `xl/pivotCache/pivotCacheRecords${numero}.xml`

    if (numero && zip.file(registros)) {
      zip.file(registros, registrosXml(campos, filas.length))
    }
  }

  /* --- Las dinámicas: sus valores marcados --- */

  for (const file of zip.file(/xl\/pivotTables\/pivotTable\d+\.xml/)) {
    const rels = zip.file(
      file.name.replace(/pivotTables\/(.*)$/, 'pivotTables/_rels/$1.rels'),
    )

    const destino = rels ? await rels.async('string') : ''

    // Solo las que leen del caché de la hoja de datos: las demás son de otras
    // hojas de la planilla y no se tocan
    if (![...cachesDelCorte].some((cache) => destino.includes(cache))) continue

    const tabla = await file.async('string')

    zip.file(file.name, dinamicaConCorte(tabla, campos))
  }

  /* --- La segmentación de campañas --- */

  for (const file of zip.file(/xl\/slicerCaches\/slicerCache\d+\.xml/)) {
    const slicer = await file.async('string')

    zip.file(file.name, segmentacionConCorte(slicer, campos))
  }

  /* --- El rango con nombre del autofiltro, que Excel guarda aparte --- */

  const sheetId = [
    ...workbook.matchAll(/<sheet name="([^"]*)"[^>]*\/>/g),
  ].findIndex((match) => match[1] === hoja[1])

  // El reemplazo va con función y no con cadena: el rango lleva `$` por todos
  // lados —`$A$1:$M$500`— y en una cadena de reemplazo `$1` sería el grupo
  const rangoConNombre =
    `'${hoja[1]}'!$A$1:$${letraUltima}$${filas.length + 1}`

  let libroXml = workbook.replace(
    new RegExp(
      `(<definedName name="_xlnm._FilterDatabase" localSheetId="${sheetId}"[^>]*>)[^<]*(</definedName>)`,
    ),
    (_todo, apertura: string, cierre: string) =>
      `${apertura}${rangoConNombre}${cierre}`,
  )

  /**
   * El orden de recálculo se quita.
   *
   * Es una lista de las celdas con fórmula tal como estaban antes; con filas
   * nuevas queda desfasada y Excel abre el archivo avisando de que hay que
   * repararlo. Sin ella lo rehace solo y no dice nada.
   */
  zip.remove('xl/calcChain.xml')

  let tiposXml =
    (await leer('[Content_Types].xml'))?.replace(
      /<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/,
      '',
    ) ?? null

  let relsXml = workbookRels.replace(
    /<Relationship[^>]*calcChain\.xml"[^>]*\/>/,
    '',
  )

  /* --- Las hojas que se agregan al final --- */

  /**
   * Una hoja nueva se anota en tres sitios a la vez.
   *
   * El libro le pone nombre, el archivo de relaciones dice en qué XML vive y
   * [Content_Types] declara de qué tipo es. Si los tres no cuadran, Excel abre
   * el archivo pidiendo repararlo, así que se tocan juntos.
   */
  const estiloEncabezado = styleOf(readCells(encabezado.body).get('A'))

  for (const extra of extras) {
    // Llenar dos veces el mismo archivo no puede dejar la hoja repetida: con
    // dos pestañas del mismo nombre, Excel no abre
    const previa = [
      ...libroXml.matchAll(/<sheet name="([^"]*)"[^>]*r:id="(rId\d+)"[^>]*\/>/g),
    ].find((match) => match[1] === extra.nombre)

    const destino = previa
      ? new RegExp(`Id="${previa[2]}"[^>]*Target="([^"]+)"`).exec(relsXml)?.[1]
      : null

    if (destino) {
      zip.file(
        `xl/${destino.replace(/^\/?xl\//, '')}`,
        hojaExtraXml(extra, estiloEncabezado),
      )

      continue
    }

    const usados = zip
      .file(/xl\/worksheets\/sheet\d+\.xml/)
      .map((file) => Number(/sheet(\d+)\.xml/.exec(file.name)?.[1] ?? 0))

    const numero = Math.max(0, ...usados) + 1
    const ruta = `xl/worksheets/sheet${numero}.xml`

    const rId = `rId${
      Math.max(
        0,
        ...[...relsXml.matchAll(/Id="rId(\d+)"/g)].map((match) => Number(match[1])),
      ) + 1
    }`

    const sheetIdNuevo =
      Math.max(
        0,
        ...[...libroXml.matchAll(/<sheet [^>]*sheetId="(\d+)"/g)].map((match) =>
          Number(match[1]),
        ),
      ) + 1

    zip.file(ruta, hojaExtraXml(extra, estiloEncabezado))

    relsXml = relsXml.replace(
      '</Relationships>',
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${numero}.xml"/></Relationships>`,
    )

    libroXml = libroXml.replace(
      '</sheets>',
      `<sheet name="${escape(extra.nombre)}" sheetId="${sheetIdNuevo}" r:id="${rId}"/></sheets>`,
    )

    if (tiposXml) {
      tiposXml = tiposXml.replace(
        '</Types>',
        `<Override PartName="/${ruta}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
      )
    }
  }

  zip.file('xl/workbook.xml', libroXml)
  zip.file('xl/_rels/workbook.xml.rels', relsXml)

  if (tiposXml) zip.file('[Content_Types].xml', tiposXml)

  return {
    blob: await zip.generateAsync({
      type: 'blob',
      // Sin esto el zip sale sin comprimir, y la planilla —que trae varias
      // hojas con historia— pasa de tres megas a veinte
      compression: 'DEFLATE',
      mimeType:
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }),
    filas: filas.length,
    sinDato,
  }
}

/* ------------------------------------------------------------------ *
 * Lo que la planilla sabe de cada asesor
 * ------------------------------------------------------------------ */

/**
 * Las tablas que la planilla consulta en el otro archivo.
 *
 * ASESOR, CAMPAÑA y EMBUDO son fórmulas que miran «LLAMADAS POR ASESOR.xlsx»,
 * en el OneDrive de la operación. Excel guarda dentro de la planilla una copia
 * de lo que esas fórmulas leyeron, y es de ahí de donde salen estas tablas: con
 * ellas la pantalla puede mostrar las mismas tres dinámicas que va a tener el
 * Excel, sin abrir nada.
 *
 * Si el otro archivo cambia y la planilla no se ha vuelto a abrir, esta copia
 * queda vieja. Es lo mismo que le pasa a la planilla, así que pantalla y Excel
 * dicen lo mismo.
 */
export interface Directorio {
  /** Código del asesor (cédula) → su nombre */
  asesores: Map<string, string>
  /** Código del asesor → la campaña en la que está */
  campanas: Map<string, string>
  /** Código de tipificación → en qué parte del embudo cae */
  embudo: Map<string, string>
}

/** Lo que se muestra cuando la tipificación no está clasificada */
export const SIN_CLASIFICAR = 'SIN CLASIFICAR'

/**
 * Lee del .xlsx las tablas cacheadas del archivo externo.
 *
 * Se leen por posición de columna, que es como las miran las fórmulas de la
 * planilla: en Hoja1 el nombre está en A, la cédula en B y la campaña en C; en
 * Embudo, el código en A y la clasificación en H.
 */
export async function leerDirectorio(plantilla: ArrayBuffer): Promise<Directorio> {
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(plantilla)

  const asesores = new Map<string, string>()
  const campanas = new Map<string, string>()
  const embudo = new Map<string, string>()

  for (const file of zip.file(/xl\/externalLinks\/externalLink\d+\.xml/)) {
    const xml = await file.async('string')

    const hojas = [...xml.matchAll(/<sheetName val="([^"]*)"\/>/g)].map(
      (match) => match[1],
    )

    // Las hojas sin datos cacheados vienen como `<sheetData sheetId="0"/>`, y
    // hay que dejarlas fuera: si no, se llevarían por delante el contenido de
    // la siguiente y las tablas quedarían cambiadas de hoja
    for (const bloque of xml.matchAll(
      /<sheetData sheetId="(\d+)"(?![^>]*\/>)[^>]*>([\s\S]*?)<\/sheetData>/g,
    )) {
      const nombre = hojas[Number(bloque[1])] ?? ''

      for (const fila of bloque[2].matchAll(/<row r="\d+">([\s\S]*?)<\/row>/g)) {
        const celdas = new Map<string, string>()

        for (const celda of fila[1].matchAll(
          /<cell r="([A-Z]+)\d+"[^>]*>(?:<v>([\s\S]*?)<\/v>)?<\/cell>/g,
        )) {
          celdas.set(celda[1], celda[2] ?? '')
        }

        if (/hoja1/i.test(nombre)) {
          const cedula = celdas.get('B')

          // La primera fila es el encabezado («Cedula»), no un asesor
          if (cedula && /^\d+$/.test(cedula)) {
            if (celdas.get('A')) asesores.set(cedula, celdas.get('A') ?? '')
            if (celdas.get('C')) campanas.set(cedula, celdas.get('C') ?? '')
          }
        }

        if (/embudo/i.test(nombre)) {
          const codigo = celdas.get('A')

          if (codigo && celdas.get('H')) embudo.set(codigo, celdas.get('H') ?? '')
        }
      }
    }
  }

  return { asesores, campanas, embudo }
}
