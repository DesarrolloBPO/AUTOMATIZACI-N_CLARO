import { ACTIVOS_OT_PATH, FLAT_BASE_PATH, folders } from './folders.mjs'
import { deltaInicial, leerDelta, recortarItem } from './graph.mjs'

/**
 * Vigilante de la biblioteca: avisa en cuanto entra o cambia un archivo.
 *
 * Novedades vivía del sondeo del panel —cada 15 segundos y con la caché de la
 * API por medio—, así que una base tardaba media vuelta larga en aparecer.
 * Aquí se pregunta por el delta de Graph, que devuelve **solo lo que cambió**
 * desde el token anterior: casi siempre nada. Pesa tan poco que se puede
 * preguntar cada pocos segundos, y lo que encuentra se empuja al navegador en
 * vez de esperar a que vuelva a preguntar.
 *
 * No se usan los avisos de Graph (webhooks) porque exigen una URL pública a la
 * que Microsoft pueda hacer POST, y esta API vive en localhost.
 */

/**
 * Cada cuánto se pregunta por el delta.
 *
 * Es una petición diminuta que casi siempre vuelve vacía —unos cientos de
 * bytes—, así que preguntar cada segundo no pesa, y solo se pregunta mientras
 * alguien tenga la pantalla abierta.
 *
 * Bajarlo de aquí ya no se nota: a partir de este punto lo que manda es lo que
 * tarde SharePoint en registrar el cambio en su propio delta, que es un
 * retraso que no depende de nosotros. Se mueve con `WATCH_MS` en el .env.
 */
const WATCH_MS = Number(process.env.WATCH_MS ?? 1_000)

/** Hasta dónde se estira la espera cuando Graph falla vuelta tras vuelta */
const ESPERA_MAX_MS = 60_000

/** Id de la carpeta de bases planas, el mismo que usa la interfaz */
export const ID_BASE_PLANA = 'BASE-PLANA'

/** Id de la carpeta de Activos OT, la otra de la que salen bases */
export const ID_ACTIVOS_OT = 'ACTIVOS-OT'

/** Las carpetas vigiladas: las 8 de canal, bases planas y Activos OT */
const vigiladas = [
  ...folders.map((folder) => ({ id: folder.id, path: folder.drivePath })),
  { id: ID_BASE_PLANA, path: FLAT_BASE_PATH },
  { id: ID_ACTIVOS_OT, path: ACTIVOS_OT_PATH },
]

/**
 * A qué carpeta vigilada pertenece un archivo, si es que a alguna.
 *
 * El delta cubre la biblioteca entera, así que la mayoría de lo que llega no
 * nos toca. La ruta viene como `/drives/{id}/root:/6. BASES.../SMS OUT/...`,
 * con los espacios y las tildes escapados, y las bases no cuelgan directo de
 * la carpeta del canal sino de `Gestión <Mes>-<Año>/<dd-MM-yyyy>`: por eso se
 * compara con `startsWith` y no por igualdad.
 */
function carpetaDe(item) {
  const bruta = item.parentReference?.path

  if (!bruta) return null

  const marca = bruta.indexOf('root:')

  if (marca === -1) return null

  const cruda = bruta.slice(marca + 'root:'.length).replace(/^\/+/, '')

  let ruta

  try {
    ruta = decodeURIComponent(cruda)
  } catch {
    // Ruta mal escapada: se compara tal cual, que es mejor que perder el aviso
    ruta = cruda
  }

  const carpeta = vigiladas.find(
    (opcion) => ruta === opcion.path || ruta.startsWith(`${opcion.path}/`),
  )

  return carpeta?.id ?? null
}

const oyentes = new Set()

let corriendo = false
let temporizador = null
let deltaLink = null
let espera = WATCH_MS

function avisar(cambios) {
  for (const oyente of oyentes) {
    try {
      oyente(cambios)
    } catch (cause) {
      console.warn(`[watch] Un oyente falló: ${cause.message}`)
    }
  }
}

async function vuelta() {
  try {
    // La primera vez se pide el token de «de aquí en adelante»: lo que ya está
    // en las carpetas no es novedad
    deltaLink ??= await deltaInicial()

    const { items, deltaLink: siguiente } = await leerDelta(deltaLink)

    deltaLink = siguiente
    espera = WATCH_MS

    const cambios = []

    for (const item of items) {
      // Las carpetas de cada día se crean todo el tiempo y no son novedad. Lo
      // borrado sí entra: no se sabe si era archivo o carpeta, y quitar un id
      // que no estaba no hace daño
      const eliminado = Boolean(item.deleted)

      if (item.folder && !eliminado) continue

      const folderId = carpetaDe(item)

      if (!folderId) continue

      cambios.push({ folderId, item: recortarItem(item), eliminado })
    }

    if (cambios.length) avisar(cambios)
  } catch (cause) {
    if (cause.status === 410) {
      // El token caducó: se empieza de nuevo desde ahora. Se pierde lo que
      // haya pasado entre medias, que el sondeo de respaldo recoge igual
      deltaLink = null
      console.warn('[watch] El token de delta caducó; se pide uno nuevo.')
    } else {
      espera = Math.min(espera * 2, ESPERA_MAX_MS)
      console.warn(
        `[watch] No se pudo leer el delta: ${cause.message}. ` +
          `Reintento en ${Math.round(espera / 1000)} s.`,
      )
    }
  } finally {
    // Encadenado y no por intervalo: si una vuelta se demora, la siguiente no
    // se le encima
    if (corriendo) temporizador = setTimeout(vuelta, espera)
  }
}

/**
 * Empieza a avisar de los cambios, y devuelve cómo dejar de escuchar.
 *
 * El vigilante solo corre mientras haya alguien escuchando: sin ninguna
 * pantalla abierta no tiene sentido preguntarle a Graph toda la noche.
 */
export function vigilar(oyente) {
  oyentes.add(oyente)

  if (!corriendo) {
    corriendo = true
    // Sin esperar la primera vuelta: quien se acaba de conectar quiere ver lo
    // de ahora
    temporizador = setTimeout(vuelta, 0)
  }

  return () => {
    oyentes.delete(oyente)

    if (oyentes.size) return

    corriendo = false

    if (temporizador) {
      clearTimeout(temporizador)
      temporizador = null
    }

    // El token se guarda: si alguien vuelve a abrir la pantalla en un rato, la
    // primera vuelta trae lo que entró mientras no había nadie
  }
}
