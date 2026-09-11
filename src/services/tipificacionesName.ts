import { parseDateFromName } from './sendsFromGraph'
import type { ChannelRules } from './tipificaciones'

/**
 * El nombre con el que sale el documento de Tipificaciones.
 *
 * La operación saca tres cortes al día por cada canal y grupo —Blaster Out,
 * Voice Out, Blaster Recu y Voice Recu—, y cada corte se
 * entrega como «Lote N». Escribir eso a mano en cada descarga es tan mecánico
 * como equivocarse, así que se propone solo a partir de lo que se cargó:
 *
 *   Blaster Out 18-08-2026 Lote 2
 *
 * El canal y el grupo salen del nombre de la base y de la campaña con la que
 * está en OCM; la fecha, del nombre de la base —no del día de hoy, para que
 * gestionar hoy una base de ayer no la renombre—; y el lote, de cuántas veces
 * se descargó ya ese corte.
 *
 * El nombre es una propuesta: el campo se sigue pudiendo escribir a mano.
 */

/** Lo que hace falta de cada archivo cargado para armar el nombre */
export interface NameSource {
  name: string
  /** Campaña de la carga de OCM; los archivos del equipo no la traen */
  campaign?: string | null
  /** Fecha de la carga en OCM (yyyy-mm-dd), cuando se conoce */
  date?: string | null
}

/** Cortes que la operación saca al día por cada canal y grupo */
export const CORTES_POR_DIA = 3

/**
 * Canales, por cómo se nombran las bases.
 *
 * `Agentes` es Voice: así se llaman en OCM las bases que trabajan los asesores
 * («Base_Recupero_Agentes_18-08-2026»).
 */
const CANALES: { label: string; pattern: RegExp }[] = [
  { label: 'Blaster', pattern: /blaster/i },
  { label: 'Voice', pattern: /agentes|voice/i },
  { label: 'SMS', pattern: /(^|[^a-z])sms([^a-z]|$)/i },
  { label: 'WhatsApp', pattern: /whats?app|wpp/i },
]

/** Las bases de recuperación se nombran «Recupero» o «Recuperacion» */
const RECUPERACION = /recupe/i

/** Canal de una base por su nombre; null si el nombre no lo dice */
function canalDe(name: string): string | null {
  return CANALES.find((canal) => canal.pattern.test(name))?.label ?? null
}

/**
 * El canal de la pantalla que le toca a una base por su nombre.
 *
 * Es lo que decide de qué columna se leen las tipificaciones y con qué filtro,
 * así que acertarlo solo ahorra el paso de elegirlo a mano —y el error de
 * comparar una base de Blaster con las reglas de Voice—. Devuelve null cuando
 * el nombre no lo dice o cuando es de un canal que esta pantalla no trabaja,
 * como SMS: ahí se queda el que esté elegido.
 *
 * En Blaster hace falta además el grupo: Recu y Out cuentan los interesados
 * distinto mientras Out no haga el cambio, así que una base de Recu con las
 * reglas de Out da de menos. El grupo sale de lo mismo que en el nombre del
 * documento —la palabra «recupero» del archivo o de la campaña—, por eso entra
 * también la campaña de OCM.
 */
export function detectChannel(
  name: string,
  campaign?: string | null,
): ChannelRules['id'] | null {
  const canal = canalDe(name)

  if (canal === 'Blaster') {
    return grupoDe(name, campaign) === 'Recu' ? 'blaster-recu' : 'blaster-out'
  }

  if (canal === 'Voice') return 'voice'

  return null
}

/**
 * Grupo de una base: Out o Recu.
 *
 * Manda la palabra «recupero» del nombre o de la campaña. Si no está, es Out
 * —que es como se llama en la operación al grupo de Hogar—. Una base de otra
 * campaña (Bavaria, por ejemplo) se queda con el nombre de su campaña, que es
 * lo único que la describe.
 *
 * Va «Recu» y no «Recuperación» porque así lo nombra la operación.
 */
function grupoDe(name: string, campaign?: string | null): string {
  if (RECUPERACION.test(name) || RECUPERACION.test(campaign ?? '')) {
    return 'Recu'
  }

  if (!campaign || /hogar|out/i.test(campaign)) return 'Out'

  return campaign.trim()
}

/** dd-mm-aaaa a partir de un yyyy-mm-dd */
function toLocalDate(value: string) {
  const [year, month, day] = value.split('-')

  return `${day}-${month}-${year}`
}

/** La fecha de hoy en dd-mm-aaaa, para cuando la base no la trae en el nombre */
function todayLabel() {
  const today = new Date()
  const pad = (value: number) => String(value).padStart(2, '0')

  return (
    `${pad(today.getDate())}-${pad(today.getMonth() + 1)}-` +
    `${today.getFullYear()}`
  )
}

/**
 * Cómo se llama el lote según cuántas descargas van de ese corte.
 *
 * Los tres cortes del día son Lote 1, 2 y 3. De ahí en adelante ya no hay más
 * cortes que numerar, así que se repite el último con un contador entre
 * paréntesis: «Lote 3 (1)», «Lote 3 (2)». Es lo que pasa cuando se vuelve a
 * bajar un corte ya entregado.
 */
export function loteLabel(downloads: number): string {
  if (downloads < CORTES_POR_DIA) return `Lote ${downloads + 1}`

  return `Lote ${CORTES_POR_DIA} (${downloads - CORTES_POR_DIA + 1})`
}

export interface SuggestedName {
  /** El nombre propuesto, sin la extensión */
  name: string
  /** Canal y grupo, para decirlo en pantalla */
  label: string
  /** Clave del contador de cortes: canal, grupo y fecha de la base */
  key: string
  /** Cuántas veces se descargó ya ese corte */
  downloads: number
}

/**
 * El nombre propuesto para lo que está cargado.
 *
 * Se mira el primer archivo: los lotes de un corte son de la misma base, así
 * que el canal, el grupo y la fecha son los mismos para todos. Sin archivos no
 * hay nada que proponer y devuelve null.
 */
export function suggestName(
  sources: NameSource[],
  cortes: Record<string, number>,
  /** Canal elegido en la pantalla, por si el nombre del archivo no lo dice */
  fallbackChannel?: string,
): SuggestedName | null {
  const [first] = sources

  if (!first) return null

  const canal = canalDe(first.name) ?? fallbackChannel ?? 'Gestión'
  const grupo = grupoDe(first.name, first.campaign)

  const fecha = parseDateFromName(first.name) ?? first.date ?? null
  const fechaLabel = fecha ? toLocalDate(fecha) : todayLabel()

  // La clave lleva la fecha de la base: así el contador se reinicia solo al
  // cambiar de día, sin tener que limpiar nada
  const key = `${canal}|${grupo}|${fecha ?? fechaLabel}`

  const downloads = cortes[key] ?? 0

  return {
    name: `${canal} ${grupo} ${fechaLabel} ${loteLabel(downloads)}`,
    label: `${canal} ${grupo}`,
    key,
    downloads,
  }
}

/* ------------------------------------------------- el contador de cortes */

const STORAGE_KEY = 'tipificaciones-cortes'

export type CorteCounts = Record<string, number>

export function readCortes(): CorteCounts {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)

    return raw ? (JSON.parse(raw) as CorteCounts) : {}
  } catch {
    // Un JSON corrupto no debe tumbar la pantalla: se empieza de cero
    return {}
  }
}

function writeCortes(counts: CorteCounts): CorteCounts {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(counts))
  } catch {
    // Sin almacenamiento el contador solo dura lo que dure la pantalla abierta
  }

  return counts
}

/** Suma una descarga a un corte y devuelve el contador ya guardado */
export function addCorte(counts: CorteCounts, key: string): CorteCounts {
  return writeCortes({ ...counts, [key]: (counts[key] ?? 0) + 1 })
}

/**
 * Deshace una descarga.
 *
 * Hace falta porque la app no se entera de que el archivo se borró: si alguien
 * bajó el Lote 1 para probar y lo mandó a la papelera, el corte sigue sin
 * entregarse y el siguiente documento tiene que volver a ser el Lote 1.
 *
 * Su contrario es `addCorte`, que también se usa a mano: los cortes que se
 * entregaron sin pasar por aquí —armados a la antigua— se suman con un clic
 * para que el siguiente lote salga con el número que va.
 */
export function removeCorte(counts: CorteCounts, key: string): CorteCounts {
  const value = (counts[key] ?? 0) - 1

  if (value <= 0) {
    const { [key]: _, ...rest } = counts

    return writeCortes(rest)
  }

  return writeCortes({ ...counts, [key]: value })
}
