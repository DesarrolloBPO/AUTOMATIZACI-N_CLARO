import { campaignFromFileName } from './campaign'
import { stripExtension } from './download'
import type { DriveItem } from './graph'
import type { SendRecord } from '../data/sends'
import type { SharePointFolder } from '../data/sharepointFolders'

function pad(value: number) {
  return String(value).padStart(2, '0')
}

/** Fecha local en formato yyyy-mm-dd, que es lo que espera el filtro */
function toLocalDate(date: Date) {
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
}

/** Hora local en formato HH:mm:ss */
function toLocalTime(date: Date) {
  return `${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
}

function isValidDate(year: number, month: number, day: number) {
  if (year < 2000 || year > 2099) return false
  if (month < 1 || month > 12) return false
  if (day < 1 || day > 31) return false

  const date = new Date(year, month - 1, day)

  return (
    date.getFullYear() === year &&
    date.getMonth() === month - 1 &&
    date.getDate() === day
  )
}

/**
 * Busca la fecha en el nombre del archivo.
 * Las bases se nombran de varias formas (2026-08-10, 10_08_2026, 20260810),
 * así que se prueban los formatos usados en la operación y, si ninguno cuadra,
 * se devuelve null para caer en la fecha de modificación.
 */
export function parseDateFromName(name: string): string | null {
  // yyyy-mm-dd con separador - _ . o /
  const iso = name.match(/(?<!\d)(\d{4})[-_./](\d{1,2})[-_./](\d{1,2})(?!\d)/)

  if (iso) {
    const [, year, month, day] = iso.map(Number)

    if (isValidDate(year, month, day)) {
      return `${year}-${pad(month)}-${pad(day)}`
    }
  }

  // dd-mm-yyyy con separador - _ . o /
  const local = name.match(/(?<!\d)(\d{1,2})[-_./](\d{1,2})[-_./](\d{4})(?!\d)/)

  if (local) {
    const [, day, month, year] = local.map(Number)

    if (isValidDate(year, month, day)) {
      return `${year}-${pad(month)}-${pad(day)}`
    }
  }

  // Ocho dígitos seguidos: yyyymmdd o ddmmyyyy según dónde quede el año
  const compact = name.match(/(?<!\d)(\d{8})(?!\d)/)

  if (compact) {
    const digits = compact[1]

    const asIso = {
      year: Number(digits.slice(0, 4)),
      month: Number(digits.slice(4, 6)),
      day: Number(digits.slice(6, 8)),
    }

    if (isValidDate(asIso.year, asIso.month, asIso.day)) {
      return `${asIso.year}-${pad(asIso.month)}-${pad(asIso.day)}`
    }

    const asLocal = {
      day: Number(digits.slice(0, 2)),
      month: Number(digits.slice(2, 4)),
      year: Number(digits.slice(4, 8)),
    }

    if (isValidDate(asLocal.year, asLocal.month, asLocal.day)) {
      return `${asLocal.year}-${pad(asLocal.month)}-${pad(asLocal.day)}`
    }
  }

  return null
}

/**
 * Número de lote del nombre del archivo.
 *
 * Las bases grandes se parten en lotes y cada lote se sube a RealBot por
 * separado, así que un archivo es un envío: `Base_Recupero_Whatsapp_13-08-2026
 * Lote 4.xlsx` es el cuarto envío de ese día.
 *
 * Ese número importa porque los lotes de una misma base tienen casi todos la
 * misma cantidad de filas —el 13/08 hubo ocho de 129—, y entonces la cantidad
 * sola no alcanza para saber cuál envío de RealBot es cuál.
 */
export function parseBatchFromName(name: string): number | null {
  const match = stripExtension(name).match(/lote\s*[-_]?\s*(\d{1,3})(?!\d)/i)

  return match ? Number(match[1]) : null
}

/**
 * Convierte un archivo de SharePoint en un registro de envío.
 * El canal y el grupo salen de la carpeta que lo contiene; la fecha, del
 * nombre del archivo cuando se puede leer y si no, de su última modificación.
 */
export function toSendRecord(
  item: DriveItem,
  folder: SharePointFolder,
): SendRecord {
  const modified = new Date(item.lastModifiedDateTime)

  return {
    id: item.id,
    date: parseDateFromName(item.name) ?? toLocalDate(modified),
    time: toLocalTime(modified),
    channel: folder.channel,
    group: folder.group,
    quantity: null,
    batch: parseBatchFromName(item.name),
    campaign: campaignFromFileName(item.name),
    done: false,
    doneAt: null,
    fileName: item.name,
    webUrl: item.webUrl,
    sizeBytes: item.size,
    modifiedBy: item.lastModifiedBy?.user?.displayName,
  }
}

/** Ordena por fecha y hora, del envío más reciente al más antiguo */
export function sortSends(sends: SendRecord[]): SendRecord[] {
  return [...sends].sort((a, b) => {
    const byDate = b.date.localeCompare(a.date)

    return byDate !== 0 ? byDate : b.time.localeCompare(a.time)
  })
}
