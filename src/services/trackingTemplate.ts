import templateUrl from '../docs/seguimientoMensajes.xlsx?url'

import { patchSheet } from './trackingSheet'
import type { Grid } from './trackingSheet'

/**
 * El Excel de seguimiento no se arma desde cero: se parte de la plantilla
 * src/docs/seguimientoMensajes.xlsx y solo se le reemplazan las filas.
 *
 * Así el archivo sale idéntico al que se envía a diario —el azul del
 * encabezado, la fuente, los bordes, los formatos de fecha y hora— sin tener
 * que reproducir esos estilos a mano. SheetJS en su versión libre además no
 * escribe colores ni fuentes, así que partir de la plantilla es la única forma
 * de conservarlos.
 */

/** Dónde vive la hoja dentro del xlsx, que por dentro es un zip */
const SHEET_PATH = 'xl/worksheets/sheet1.xml'

let template: Promise<ArrayBuffer> | null = null

/** La plantilla se descarga una sola vez por sesión */
function loadTemplate() {
  template ??= fetch(templateUrl)
    .then((response) => {
      if (!response.ok) {
        throw new Error('No se pudo leer la plantilla de seguimiento.')
      }

      return response.arrayBuffer()
    })
    .catch((error: unknown) => {
      // No se deja cacheada una promesa rechazada: el siguiente intento
      // vuelve a pedir la plantilla
      template = null

      throw error
    })

  return template
}

/** Devuelve la plantilla con la hoja reemplazada por la cuadrícula recibida */
export async function buildFromTemplate(
  grid: Grid,
  widths: (number | undefined)[],
): Promise<Blob> {
  const [{ default: JSZip }, buffer] = await Promise.all([
    import('jszip'),
    loadTemplate(),
  ])

  const zip = await JSZip.loadAsync(buffer)

  const sheet = await zip.file(SHEET_PATH)?.async('string')

  if (!sheet) {
    throw new Error('La plantilla de seguimiento no tiene la hoja esperada.')
  }

  zip.file(SHEET_PATH, patchSheet(sheet, grid, widths))

  return zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    mimeType:
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}
