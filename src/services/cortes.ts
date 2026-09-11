import { SIN_CLASIFICAR } from './plantillaCortes'
import type {
  CeldaHoja,
  Directorio,
  FilaCorte,
  HojaExtra,
} from './plantillaCortes'

/**
 * Los cortes: la gestión del día leída de OCM y resumida en tablas dinámicas.
 *
 * La operación saca tres cortes al día y de cada uno arma la misma planilla,
 * con sus tres dinámicas. Hasta ahora eso salía del panel de OCM a mano
 * —generar el informe de dos campañas, exportar el CSV, quitar los usuarios que
 * no son asesores, pegar y refrescar—; aquí se elige campaña y día, y el Excel
 * sale hecho.
 *
 * Lo que llega de OCM es **una fila por gestión**, no un resumen: así una sola
 * lectura alcanza para las tres tablas y para el Excel.
 */

/** Una campaña de OCM */
export interface Campana {
  id: string
  name: string
}

/** Una gestión del informe «Tipificaciones por asesor» de OCM */
export interface Gestion {
  /** El asesor, por su código de empleado */
  agent: string
  /** Cuándo se cerró la gestión: `2026-08-27T08:09:19`, hora de la operación */
  fecha: string
  /** CallManual, CallPredictive… */
  typecall: string
  /** El skill del marcador: RECU_HOGARManual, hogarMotor… */
  skill: string
  /** El código de la tipificación. Los negativos son estados del marcador */
  result: number
  /** La tipificación, tal como la eligió el asesor */
  resultdesc: string
  /** Segundos de timbrado */
  timering: number
  /** Segundos de conversación */
  timecall: number
  /** Segundos de tipificación después de colgar */
  timeacw: number
}

async function api<T>(path: string): Promise<T> {
  const response = await fetch(path)

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    throw new Error(body?.error ?? `OCM respondió ${response.status}.`)
  }

  return (await response.json()) as T
}

/** Las campañas de OCM, para el selector */
export async function fetchCampanas(force = false): Promise<{
  campaigns: Campana[]
  syncedAt: string
}> {
  return api(force ? '/api/ocm/campanas?force=1' : '/api/ocm/campanas')
}

/**
 * Las gestiones de una campaña entre dos días.
 *
 * Los parámetros van con el nombre que les da OCM (`idcampaign`, `fromDate`,
 * `toDate`) porque la ruta los pasa tal cual: un informe con otros parámetros
 * entra por el mismo camino sin tocar nada.
 */
export async function fetchGestiones(
  campana: string,
  desde: string,
  hasta: string,
  force = false,
): Promise<{ rows: Gestion[]; syncedAt: string }> {
  const params = new URLSearchParams({
    idcampaign: campana,
    fromDate: desde,
    toDate: hasta,
  })

  if (force) params.set('force', '1')

  return api(`/api/ocm/informes/tipificaciones-asesor?${params}`)
}

/** La planilla que trae la aplicación, servida por la API local */
export async function fetchPlantilla(): Promise<ArrayBuffer> {
  const response = await fetch('/api/cortes/plantilla')

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    throw new Error(
      body?.error ?? `La planilla no se pudo leer (${response.status}).`,
    )
  }

  return response.arrayBuffer()
}

/* ------------------------------------------------------------------ *
 * Lo que se marcó en pantalla, guardado
 * ------------------------------------------------------------------ */

/** Lo que el módulo recuerda entre recargas */
export interface Filtros {
  /** Campañas marcadas */
  elegidas: string[]
  /** Tipificaciones desmarcadas */
  excluidas: string[]
  /** Usuarios que no son asesores y aun así entran */
  incluidos: string[]
}

/** Dónde lo guarda el navegador */
const FILTROS_KEY = 'cortes.filtros'

/**
 * Cuándo arrancó la API con la que se está hablando.
 *
 * Es lo que decide hasta cuándo vale lo guardado: mientras siga siendo la
 * misma API, lo desmarcado aguanta recargas y salidas del módulo; cuando se
 * reinicia, cambia y la selección vuelve a empezar.
 */
export async function fetchArranque(): Promise<string | null> {
  const response = await fetch('/api/health')
  const body = (await response.json().catch(() => null)) as {
    arranque?: string
  } | null

  return body?.arranque ?? null
}

/**
 * Lo guardado, si es de esta misma API.
 *
 * De otro arranque no sirve —y tampoco de una versión anterior del guardado—,
 * así que se devuelve null y la pantalla abre como siempre.
 */
export function leerFiltros(arranque: string | null): Filtros | null {
  if (!arranque) return null

  try {
    const crudo = localStorage.getItem(FILTROS_KEY)

    if (!crudo) return null

    const guardado = JSON.parse(crudo) as { arranque?: string } & Filtros

    if (guardado.arranque !== arranque) return null

    return {
      elegidas: guardado.elegidas ?? [],
      excluidas: guardado.excluidas ?? [],
      incluidos: guardado.incluidos ?? [],
    }
  } catch {
    // Un guardado ilegible no puede tumbar la pantalla: se abre sin él
    return null
  }
}

/** Guarda la selección junto al arranque al que pertenece */
export function guardarFiltros(arranque: string | null, filtros: Filtros) {
  if (!arranque) return

  try {
    localStorage.setItem(FILTROS_KEY, JSON.stringify({ arranque, ...filtros }))
  } catch {
    // Sin sitio o con el almacenamiento bloqueado se sigue igual, sin recordar
  }
}

/* ------------------------------------------------------------------ *
 * Los usuarios que no son asesores
 * ------------------------------------------------------------------ */

/**
 * Un asesor se reconoce porque su código es la cédula: solo dígitos.
 *
 * Lo que OCM devuelve en minúsculas —`soportebpo`, `calidad`— son usuarios de
 * la operación, no asesores, y sus gestiones no cuentan para el corte. Es lo
 * que se quitaba a mano del CSV antes de pegarlo en la planilla.
 */
export function esAsesor(agent: string) {
  return /^\d+$/.test(agent.trim())
}

/** Los usuarios que no son asesores presentes en la gestión, sin repetir */
export function usuariosNoAsesor(rows: Gestion[]) {
  const cuenta = new Map<string, number>()

  for (const gestion of rows) {
    if (esAsesor(gestion.agent)) continue

    cuenta.set(gestion.agent, (cuenta.get(gestion.agent) ?? 0) + 1)
  }

  return [...cuenta.entries()]
    .map(([agent, gestiones]) => ({ agent, gestiones }))
    .sort((a, b) => b.gestiones - a.gestiones)
}

/* ------------------------------------------------------------------ *
 * Las tipificaciones
 * ------------------------------------------------------------------ */

/**
 * Un estado del marcador no es una tipificación.
 *
 * OCM devuelve con código negativo lo que puso la máquina y no el asesor:
 * `ReCall` (-99) es un registro que quedó para volver a llamar y `Out of Time`
 * (-403) uno que salió fuera de horario. Las tipificaciones de verdad —las que
 * elige el asesor al cerrar— van con código positivo, incluida la venta, que
 * es el 1.
 */
export function esEstadoMarcador(gestion: Gestion) {
  return gestion.result < 0
}

/** Una tipificación de la gestión, con cuánto pesa en el corte */
export interface Tipificacion {
  resultdesc: string
  /** El código de OCM; negativo si lo puso el marcador */
  result: number
  gestiones: number
  estadoMarcador: boolean
}

/** Las tipificaciones que aparecen en la gestión, de la que más pesa a la que menos */
export function tipificacionesDe(rows: Gestion[]): Tipificacion[] {
  const cuenta = new Map<string, Tipificacion>()

  for (const gestion of rows) {
    const previa = cuenta.get(gestion.resultdesc)

    if (previa) {
      previa.gestiones += 1

      continue
    }

    cuenta.set(gestion.resultdesc, {
      resultdesc: gestion.resultdesc,
      result: gestion.result,
      gestiones: 1,
      estadoMarcador: esEstadoMarcador(gestion),
    })
  }

  return [...cuenta.values()].sort(
    (a, b) =>
      b.gestiones - a.gestiones ||
      a.resultdesc.localeCompare(b.resultdesc, 'es'),
  )
}

/* ------------------------------------------------------------------ *
 * Los campos que la planilla calcula
 * ------------------------------------------------------------------ */

/** Lo que se muestra cuando el campo viene vacío, como el «(en blanco)» de Excel */
export const SIN_DATO = '(en blanco)'

/**
 * La hora de la gestión, como número: 8, 9, 10…
 *
 * Se corta la cadena en vez de pasarla por `Date`: la fecha viene sin zona
 * (`2026-08-27T08:09:19`) y `Date` la tomaría como UTC, que en Colombia
 * correría todo cinco horas. Es la columna «hora» de la planilla, que es la que
 * las tres dinámicas usan como columnas.
 */
export function horaDe(gestion: Gestion) {
  return Number(gestion.fecha.slice(11, 13))
}

/** El día de la gestión, en yyyy-mm-dd */
export function diaDe(gestion: Gestion) {
  return gestion.fecha.slice(0, 10)
}

/**
 * El nombre del asesor, como lo resuelve la planilla.
 *
 * La planilla lo busca por cédula en el archivo de la operación; aquí se lee de
 * la copia que el propio Excel guarda dentro. Un código que no esté en esa
 * lista se muestra tal cual: es lo mismo que se vería en el Excel, donde la
 * fórmula devolvería un error.
 */
export function asesorDe(gestion: Gestion, directorio: Directorio | null) {
  return directorio?.asesores.get(gestion.agent) ?? gestion.agent
}

/** La campaña del asesor según la planilla: «Hogar - Out», «Recuperación»… */
export function campanaDe(gestion: Gestion, directorio: Directorio | null) {
  return directorio?.campanas.get(gestion.agent) ?? SIN_DATO
}

/** En qué parte del embudo cae la tipificación: Venta, Interesado, Efectivo… */
export function embudoDe(gestion: Gestion, directorio: Directorio | null) {
  return directorio?.embudo.get(String(gestion.result)) ?? SIN_CLASIFICAR
}

/**
 * Una fila del corte tal como va a la hoja «LLAMADAS POR SKILL».
 *
 * Además de lo que trae OCM van resueltas las tres columnas con fórmula, con
 * el nombre de su encabezado. La fórmula se escribe igual en el Excel; esto es
 * el valor que queda guardado al lado, y es lo que hace que las dinámicas
 * salgan bien aunque Excel las rehaga antes de calcular.
 */
export function filaDe(
  gestion: Gestion,
  directorio: Directorio | null,
): FilaCorte {
  return {
    hora: horaDe(gestion),
    agent: gestion.agent,
    fecha: gestion.fecha,
    typecall: gestion.typecall,
    skill: gestion.skill,
    result: gestion.result,
    resultdesc: gestion.resultdesc,
    timering: gestion.timering,
    timecall: gestion.timecall,
    timeacw: gestion.timeacw,
    asesor: asesorDe(gestion, directorio),
    'campaña': campanaDe(gestion, directorio),
    embudo: embudoDe(gestion, directorio),
  }
}

/* ------------------------------------------------------------------ *
 * Las dinámicas
 * ------------------------------------------------------------------ */

/** Cómo se saca de una gestión el valor por el que se agrupa */
export type Campo = (gestion: Gestion) => string

export interface PivotSpec {
  /** Los niveles de fila, de fuera hacia dentro, como en la dinámica de Excel */
  niveles: Campo[]
  /** De qué campo salen las columnas */
  columna: Campo
}

/** Un grupo de filas: su valor, lo que suma y los grupos que tiene dentro */
export interface Grupo {
  valor: string
  /** Profundidad, para sangrar la fila: 0 es el nivel de más afuera */
  nivel: number
  total: number
  /** El valor en cada columna */
  celda: (columna: string) => number
  hijos: Grupo[]
}

export interface Pivot {
  /** Los valores de columna, ordenados */
  columnas: string[]
  /** Los grupos del primer nivel; dentro de cada uno van los demás */
  filas: Grupo[]
  totalColumna: (columna: string) => number
  total: number
}

/** Lo que va acumulando cada grupo mientras se recorre la gestión */
interface Acumulado {
  valor: string
  total: number
  celdas: Map<string, number>
  hijos: Map<string, Acumulado>
}

function nuevoAcumulado(valor: string): Acumulado {
  return { valor, total: 0, celdas: new Map(), hijos: new Map() }
}

/**
 * Las columnas se ordenan como números cuando lo son.
 *
 * La columna de las tres dinámicas es la hora, y ordenada como texto el 10
 * caería antes que el 8.
 */
function ordenarColumnas(columnas: string[]) {
  const numericas = columnas.every((columna) => /^-?\d+$/.test(columna))

  return [...columnas].sort((a, b) =>
    numericas ? Number(a) - Number(b) : a.localeCompare(b, 'es'),
  )
}

/** Convierte lo acumulado en grupos ya ordenados, de mayor a menor */
function aGrupos(acumulados: Map<string, Acumulado>, nivel: number): Grupo[] {
  return [...acumulados.values()]
    .sort((a, b) => b.total - a.total || a.valor.localeCompare(b.valor, 'es'))
    .map((acumulado) => ({
      valor: acumulado.valor,
      nivel,
      total: acumulado.total,
      celda: (columna: string) => acumulado.celdas.get(columna) ?? 0,
      hijos: aGrupos(acumulado.hijos, nivel + 1),
    }))
}

/**
 * Arma una dinámica sobre las gestiones, con sus niveles de fila.
 *
 * Es la misma cuenta que hace Excel —agrupar y contar—, y con la misma forma
 * que tienen las tres de la planilla: varios campos en filas, la hora en
 * columnas y el conteo como valor. Se hace aquí y no en el servidor porque las
 * tres salen del mismo conjunto de filas: pedirlo una vez y cruzarlo tres veces
 * es una lectura de OCM en lugar de tres.
 */
export function pivot(rows: Gestion[], spec: PivotSpec): Pivot {
  const raiz = new Map<string, Acumulado>()
  const columnas = new Set<string>()
  const totalesColumna = new Map<string, number>()
  let total = 0

  for (const gestion of rows) {
    const columna = spec.columna(gestion).trim() || SIN_DATO

    columnas.add(columna)
    totalesColumna.set(columna, (totalesColumna.get(columna) ?? 0) + 1)
    total += 1

    let nivel = raiz

    for (const campo of spec.niveles) {
      const valor = campo(gestion).trim() || SIN_DATO

      let acumulado = nivel.get(valor)

      if (!acumulado) {
        acumulado = nuevoAcumulado(valor)
        nivel.set(valor, acumulado)
      }

      acumulado.total += 1
      acumulado.celdas.set(columna, (acumulado.celdas.get(columna) ?? 0) + 1)

      nivel = acumulado.hijos
    }
  }

  return {
    columnas: ordenarColumnas([...columnas]),
    filas: aGrupos(raiz, 0),
    totalColumna: (columna) => totalesColumna.get(columna) ?? 0,
    total,
  }
}

/* ------------------------------------------------------------------ *
 * La primera dinámica, partida por asesores
 * ------------------------------------------------------------------ */

/**
 * Cuántos asesores entran en cada bloque.
 *
 * La dinámica de «Asesor y embudo» sale con toda la operación junta, y para
 * mirar un grupo había que filtrar asesor por asesor. Se parte de a seis, que
 * es lo que se revisa de una sentada.
 */
export const ASESORES_POR_BLOQUE = 6

/** Aplana el árbol de grupos en filas, que es como se pinta una dinámica */
export function aFilas(grupos: Grupo[]): Grupo[] {
  return grupos.flatMap((grupo) => [grupo, ...aFilas(grupo.hijos)])
}

/**
 * Parte una dinámica en varias, de `tamano` grupos de primer nivel cada una.
 *
 * Los grupos van en el orden que ya traían —de más gestión a menos—, así que
 * el primer bloque son los seis asesores que más gestionaron. Cada bloque es
 * una dinámica completa: sus totales son los suyos, no los del corte.
 */
export function enBloques(datos: Pivot, tamano = ASESORES_POR_BLOQUE): Pivot[] {
  if (tamano < 1 || datos.filas.length <= tamano) return [datos]

  const bloques: Pivot[] = []

  for (let inicio = 0; inicio < datos.filas.length; inicio += tamano) {
    const filas = datos.filas.slice(inicio, inicio + tamano)

    bloques.push({
      columnas: datos.columnas,
      filas,
      totalColumna: (columna) =>
        filas.reduce((suma, grupo) => suma + grupo.celda(columna), 0),
      total: filas.reduce((suma, grupo) => suma + grupo.total, 0),
    })
  }

  return bloques
}

/** Cómo se rotula un bloque: «Asesores 7 a 12» */
export function tituloDeBloque(
  indice: number,
  bloque: Pivot,
  tamano = ASESORES_POR_BLOQUE,
) {
  const desde = indice * tamano + 1
  const hasta = desde + bloque.filas.length - 1

  return desde === hasta ? `Asesor ${desde}` : `Asesores ${desde} a ${hasta}`
}

/** La hora como se rotula en la tabla: «8:00» */
export function rotuloHora(columna: string) {
  return `${columna}:00`
}

/**
 * Los bloques como hoja suelta del Excel.
 *
 * Es lo mismo que queda en pantalla: un bloque debajo del otro, cada uno con
 * sus seis asesores, su encabezado y su total. Va en una hoja aparte y con los
 * números ya calculados porque las tres dinámicas de la planilla son de Excel
 * —se rehacen al abrir el libro— y esto no se mueve: se abre, se mira y se
 * manda, sin filtrar nada.
 */
export function hojaDeBloques(
  nombre: string,
  encabezado: string,
  bloques: Pivot[],
  totalGeneral: number,
  tamano = ASESORES_POR_BLOQUE,
): HojaExtra {
  const columnas = bloques[0]?.columnas ?? []
  const filas: CeldaHoja[][] = []

  const dato = (valor: string | number | null): CeldaHoja => ({ valor })
  const titulo = (valor: string): CeldaHoja => ({ valor, encabezado: true })

  bloques.forEach((bloque, indice) => {
    filas.push([titulo(tituloDeBloque(indice, bloque, tamano))])

    filas.push([
      titulo(encabezado),
      ...columnas.map((columna) => titulo(rotuloHora(columna))),
      titulo('Total'),
      titulo('%'),
    ])

    for (const grupo of aFilas(bloque.filas)) {
      filas.push([
        // El nivel de adentro va sangrado, como en la dinámica
        dato(`${'    '.repeat(grupo.nivel)}${grupo.valor}`),
        ...columnas.map((columna) => dato(grupo.celda(columna) || null)),
        dato(grupo.total),
        dato(grupo.nivel === 0 ? porcentaje(grupo.total, totalGeneral) : null),
      ])
    }

    filas.push([
      titulo('Total del bloque'),
      ...columnas.map((columna) => dato(bloque.totalColumna(columna))),
      dato(bloque.total),
      dato(porcentaje(bloque.total, totalGeneral)),
    ])

    // Una fila en blanco, para que los bloques se lean separados
    filas.push([])
  })

  return {
    nombre,
    filas,
    anchos: [34, ...columnas.map(() => 7), 9, 8],
  }
}

/** Un porcentaje sobre el total, con un decimal: «34,5 %» */
export function porcentaje(valor: number, total: number) {
  if (!total) return '0 %'

  return `${((valor / total) * 100).toFixed(1).replace('.', ',')} %`
}

/** yyyy-mm-dd de una fecha, en hora local (no en UTC como `toISOString`) */
export function isoDate(date: Date) {
  return date.toLocaleDateString('en-CA')
}
