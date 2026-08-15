import { stripExtension } from './download'

/**
 * Palabras que no son parte de la campaña: canal, grupo y ruido habitual en
 * los nombres de las bases. Se comparan sin tildes y sin distinguir mayúsculas.
 *
 * Si aparecen nombres nuevos que ensucian la campaña, agregarlos aquí.
 */
const NOISE_WORDS = [
  'sms',
  'whatsapp',
  'whastapp',
  'wpp',
  'blaster',
  'voice',
  'ocm',
  'recuperaciones',
  'recuperacion',
  'out',
  'hogar',
  'claro',
  'base',
  'bases',
  'envio',
  'enviada',
  'operacion',
  'final',
  'copia',
  // Vistos en los nombres reales: Base_Recupero_Sms_12-08-2026 Lote 1.xlsx
  'recupero',
  'lote',
  'gestion',
]

/** Quita tildes para poder comparar contra NOISE_WORDS */
function normalize(value: string) {
  return value
    .normalize('NFD')
    .replace(/\p{Diacritic}/gu, '')
    .toLowerCase()
}

/**
 * Deduce la campaña a partir del nombre del archivo.
 *
 * Se le quitan la extensión, las fechas y las palabras de canal y grupo; lo que
 * queda es la campaña. Si no queda nada aprovechable devuelve null y la
 * campaña se puede llenar a mano.
 */
export function campaignFromFileName(fileName: string): string | null {
  let name = stripExtension(fileName)

  // Fechas en cualquiera de los formatos que se usan en la operación
  name = name
    .replace(/(?<!\d)\d{4}[-_./]\d{1,2}[-_./]\d{1,2}(?!\d)/g, ' ')
    .replace(/(?<!\d)\d{1,2}[-_./]\d{1,2}[-_./]\d{2,4}(?!\d)/g, ' ')
    .replace(/(?<!\d)\d{8}(?!\d)/g, ' ')

  // Horas tipo 08h30, 0830am, 14-30
  name = name.replace(/(?<!\d)\d{1,2}[h:]\d{2}(?!\d)/gi, ' ')

  const words = name
    .split(/[\s_\-.]+/)
    .filter(Boolean)
    .filter((word) => {
      const clean = normalize(word)

      if (NOISE_WORDS.includes(clean)) return false

      // Números sueltos y versiones (v2, v3) no dicen nada de la campaña
      if (/^v?\d+$/i.test(clean)) return false

      return true
    })

  const campaign = words.join(' ').trim()

  return campaign.length > 1 ? campaign : null
}
