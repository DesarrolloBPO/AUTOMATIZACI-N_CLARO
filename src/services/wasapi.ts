import { PlatformNotConfiguredError } from './platformError'

/**
 * Los chats de Wasapi de un día, leídos por la API local.
 *
 * Cada chat viene con su **dato**: la etapa del embudo en la que quedó
 * —Efectivo, Interesado, Venta Cantada…— o `null` si nadie lo movió, que en el
 * panel es el chat que no muestra nada encima del nombre.
 *
 * El token de Wasapi vive en el servidor y nunca sale al navegador: da acceso a
 * toda la cuenta.
 */

/** Una línea de WhatsApp de la cuenta, que en la operación es una campaña */
export interface WasapiLine {
  id: number
  /** Solo los dígitos, sin el 57 del país */
  phone: string
  /** Como la llama la operación: OUT, RECU… Sale de `WASAPI_LINES` */
  name: string
}

export interface WasapiChat {
  id: string
  contactId: number | null
  contactUuid: string | null
  name: string
  /** Solo los dígitos, sin el 57 del país */
  phone: string
  waId: string | null
  waUsername: string | null
  /** Id de la línea por la que entró el chat */
  lineId: number | null
  /** La campaña: OUT o Recuperaciones. `null` si no se pudo saber */
  line: string | null
  /** El último mensaje del chat, que es lo que se ve en la lista del panel */
  message: string
  messageType: string | null
  /** `in` lo escribió el cliente, `out` la operación */
  direction: 'in' | 'out' | null
  status: 'open' | 'hold' | 'closed' | null
  agent: string | null
  agentId: number | null
  labels: string[]
  /** La etapa del embudo. `null` es el chat que quedó en blanco */
  stage: string | null
  createdAt: string | null
  updatedAt: string | null
}

export interface WasapiDay {
  /** yyyy-mm-dd */
  date: string
  /**
   * La zona en la que se contó el día.
   *
   * Wasapi guarda todo en UTC; el día que se muestra es el de la operación, de
   * 00:00 a 23:59 de Bogotá.
   */
  timezone: string
  /**
   * El embudo que se leyó.
   *
   * Es de **una** línea: los chats de la otra no pueden estar en él y por eso
   * salen en blanco. `lineId` dice de cuál es, para poder advertirlo.
   */
  funnel: {
    uuid: string
    name: string
    lineId: number | null
    line: string | null
  }
  /** Las líneas de la cuenta, para filtrar por campaña */
  lines: WasapiLine[]
  /** Las etapas del embudo, en el orden del tablero */
  stages: string[]
  chats: WasapiChat[]
  /** Chats que quedaron sin comprobar por el tope de búsquedas */
  pending: number
  /** El día trae más chats de los que se leyeron */
  truncated: boolean
  syncedAt: string
}

/** Lo que se muestra cuando un chat no está en ninguna etapa */
export const SIN_DATO = 'En blanco'

export async function fetchWasapiChats(
  date: string,
  force = false,
): Promise<WasapiDay> {
  const params = new URLSearchParams({ date })

  if (force) params.set('force', '1')

  const response = await fetch(`/api/wasapi/chats?${params}`)

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    const motivo = body?.error ?? `Wasapi respondió ${response.status}.`

    // Sin token configurado no hay nada que leer, y eso no es una falla del
    // módulo: es que todavía nadie lo conectó
    if (response.status === 503) throw new PlatformNotConfiguredError(motivo)

    throw new Error(motivo)
  }

  return (await response.json()) as WasapiDay
}

/** La etapa tal como se muestra: la del embudo, o «En blanco» */
export function datoDe(chat: WasapiChat) {
  return chat.stage ?? SIN_DATO
}

/** Cuántos chats hay por dato, para los contadores de los filtros */
export function contarPorDato(chats: WasapiChat[]) {
  const cuenta = new Map<string, number>()

  for (const chat of chats) {
    const dato = datoDe(chat)

    cuenta.set(dato, (cuenta.get(dato) ?? 0) + 1)
  }

  return cuenta
}

/** El número por grupos, como se lee de corrido: 313 842 4338 */
export function formatPhone(digits: string) {
  return digits.length === 10
    ? `${digits.slice(0, 3)} ${digits.slice(3, 6)} ${digits.slice(6)}`
    : digits
}

/**
 * Cómo se muestra una campaña: el nombre y, entre paréntesis, su número.
 *
 *     OUT (313 842 4338)
 *
 * Cuando la línea no está nombrada en `WASAPI_LINES`, su nombre ya es el
 * número, y entonces se muestra solo: no tiene gracia repetirlo dos veces.
 */
export function etiquetaLinea(line: WasapiLine) {
  const numero = formatPhone(line.phone)

  return line.name === numero ? numero : `${line.name} (${numero})`
}

/** yyyy-mm-dd de una fecha, en hora local (no en UTC como `toISOString`) */
export function isoDate(date: Date) {
  return date.toLocaleDateString('en-CA')
}

/**
 * Un yyyy-mm-dd escrito como se lee aquí: 20/08/2026.
 *
 * A mano y no con `Date`, porque `new Date('2026-08-20')` se toma como UTC y en
 * Colombia terminaría mostrando el 19.
 */
export function fechaCorta(date: string) {
  const [year, month, day] = date.split('-')

  return year && month && day ? `${day}/${month}/${year}` : date
}

/**
 * Cómo se nombra el día que se está viendo: «hoy, 20/08/2026».
 *
 * Hoy y ayer son los dos que se miran todo el tiempo y conviene que se
 * distingan de un vistazo; los demás salen con su día de la semana.
 */
export function fechaLegible(date: string) {
  const hoy = new Date()
  const ayer = new Date(hoy)
  ayer.setDate(ayer.getDate() - 1)

  if (date === isoDate(hoy)) return `hoy, ${fechaCorta(date)}`
  if (date === isoDate(ayer)) return `ayer, ${fechaCorta(date)}`

  // Con la hora puesta se lee como local; sin ella, `Date` la toma como UTC
  const dia = new Date(`${date}T12:00:00`).toLocaleDateString('es-CO', {
    weekday: 'long',
  })

  return `${dia}, ${fechaCorta(date)}`
}
