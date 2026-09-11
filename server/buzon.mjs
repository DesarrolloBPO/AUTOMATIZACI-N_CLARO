import * as enCarpeta from './buzon-local.mjs'
import * as enSharePoint from './buzon-sharepoint.mjs'

/**
 * El buzón de los robots, en el modo que toque.
 *
 * El buzón siempre es lo mismo —una bandeja por robot y un recorrido de
 * `entrada` a `salida`—, pero puede vivir en dos sitios:
 *
 *   local        una carpeta que todos los equipos vean: compartida por red o
 *                sincronizada. Es lo más simple cuando esa carpeta existe.
 *
 *   sharepoint   la biblioteca del sitio. No depende de ningún equipo ni de
 *                que el cliente de sincronización de nadie esté sano: la
 *                aplicación deja las partes en la nube y cada robot las ve.
 *
 * Los dos hablan igual, así que la API y la pantalla no saben cuál está
 * corriendo. Se elige con `AURPA_BUZON_MODO` en el .env.
 */

const MODO = (process.env.AURPA_BUZON_MODO ?? 'local').trim().toLowerCase()

if (!['local', 'sharepoint'].includes(MODO)) {
  console.warn(
    `[buzon] Modo desconocido «${MODO}»; se usa «local». ` +
      'AURPA_BUZON_MODO admite: local, sharepoint.',
  )
}

const backend = MODO === 'sharepoint' ? enSharePoint : enCarpeta

/** En cuál de los dos modos está corriendo, para poder decirlo */
export const BUZON_MODO = MODO === 'sharepoint' ? 'sharepoint' : 'local'

/** Dónde vive el buzón: una ruta de disco, o una de la biblioteca */
export const BUZON_PATH = backend.BUZON_PATH

export const STAGES = backend.STAGES

export const listBuzon = backend.listBuzon
export const deliver = backend.deliver
export const readBuzonFile = backend.readBuzonFile
export const ensureRpa = backend.ensureRpa
export const checkBuzonConfig = backend.checkBuzonConfig
