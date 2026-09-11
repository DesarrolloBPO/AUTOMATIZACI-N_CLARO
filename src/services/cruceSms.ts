import { isoDate } from './wasapi'
import type { SendRecord, SendGroup } from '../data/sends'

/**
 * El cruce de los chats de Wasapi contra las bases de SMS.
 *
 * Las dos líneas de WhatsApp —OUT y Recuperaciones— también se usan para otras
 * cosas, así que el total del día no es lo que dejó la campaña: ahí dentro hay
 * chats que nunca recibieron un SMS. El cruce separa unos de otros: un chat
 * cuenta como de la campaña si su número está en alguna base de SMS enviada.
 *
 * Los números se comparan a diez dígitos, sin el 57 del país, que es como los
 * dejan `normalizePhone` y el módulo de Wasapi.
 */

/**
 * Cuántos días atrás se buscan las bases.
 *
 * No basta con la del día: al que recibe el SMS el lunes lo normal es que
 * conteste el martes o el miércoles, y ese chat es de la campaña igual. Tres
 * días —el del chat y los dos anteriores— cubren eso sin arrastrar bases tan
 * viejas que cualquier número terminara pareciendo de la campaña.
 */
export const DIAS_DE_BASES = 2

/** La base de SMS en la que apareció el número de un chat */
export interface OrigenSms {
  /** Día en que salió la base, yyyy-mm-dd */
  date: string
  group: SendGroup
  /** El archivo de SharePoint, para poder decir de cuál salió */
  fileName: string
}

/** Una base que no se pudo leer, para avisarlo en vez de contarla como vacía */
export interface BaseFallida {
  name: string
  motivo: string
}

/** El yyyy-mm-dd de `dias` antes de `date` */
export function diasAntes(date: string, dias: number) {
  // Al mediodía: `new Date('2026-09-04')` se toma como UTC y en Bogotá restaría
  // un día de más
  const dia = new Date(`${date}T12:00:00`)

  dia.setDate(dia.getDate() - dias)

  return isoDate(dia)
}

/**
 * Las bases de SMS que explican los chats de un día, de la más reciente a la
 * más vieja.
 *
 * Solo las que tienen archivo en SharePoint: sin archivo no hay números que
 * leer. Entran las dos campañas —Recuperaciones y OUT—, porque el chat puede
 * haber entrado por cualquiera de las dos líneas.
 *
 * Los lotes entran igual que la base original: son el mismo número repetido y
 * el cruce los junta, pero si un día solo se subieron los lotes, sin ellos no
 * quedaría nada que cruzar.
 */
export function basesDeSms(sends: SendRecord[], date: string): SendRecord[] {
  const desde = diasAntes(date, DIAS_DE_BASES)

  return sends
    .filter(
      (send) =>
        send.channel === 'SMS' &&
        Boolean(send.fileName) &&
        send.date >= desde &&
        send.date <= date,
    )
    .sort((a, b) => b.date.localeCompare(a.date))
}

/**
 * Suma los números de una base al mapa del cruce.
 *
 * Un mismo número puede estar en varias bases —se le insiste al que no
 * contesta—, y manda la primera que lo trajo: como las bases llegan de la más
 * reciente a la más vieja, esa es la que de verdad explica el chat de hoy.
 */
export function sumarBase(
  origenes: Map<string, OrigenSms>,
  base: SendRecord,
  phones: string[],
) {
  const origen: OrigenSms = {
    date: base.date,
    group: base.group,
    fileName: base.fileName ?? '',
  }

  for (const phone of phones) {
    if (!origenes.has(phone)) origenes.set(phone, origen)
  }
}

/** Cómo se lee la campaña de una base: «Recuperaciones», «Out» */
export function nombreGrupo(group: SendGroup) {
  return group === 'OUT' ? 'Out' : 'Recuperaciones'
}

/** Cómo se muestra el origen de un chat: «SMS Recuperaciones · 02/09» */
export function etiquetaOrigen(origen: OrigenSms) {
  const [, month, day] = origen.date.split('-')

  return `SMS ${nombreGrupo(origen.group)} · ${day}/${month}`
}
