import {
  downloadByPath,
  ensureFolder,
  listChildrenByPath,
  uploadToPath,
} from './graph.mjs'

/**
 * El buzón de los robots, viviendo en SharePoint.
 *
 * Es el mismo buzón de carpetas de siempre —`entrada → trabajando → salida`—
 * pero en la biblioteca en vez de en el disco de un equipo. Se hizo así porque
 * el buzón en carpeta local solo llega a los demás equipos si alguien los
 * sincroniza, y eso dependía de que el cliente de OneDrive de un PC concreto
 * estuviera sano. En SharePoint no depende de ningún equipo: la aplicación
 * deja las partes directamente en la nube y cada robot las ve desde la suya.
 *
 * Habla el mismo idioma que `buzon-local.mjs` —las mismas funciones, la misma
 * forma de los datos—, así que la pantalla y la API no notan la diferencia.
 */

/** Dónde vive el buzón dentro de la biblioteca */
export const BUZON_PATH =
  process.env.AURPA_BUZON_SHAREPOINT ??
  '6. BASES DE DATOS/Consolidado/Base activos/AuRPA_Buzon'

export const STAGES = ['entrada', 'trabajando', 'salida', 'estado', 'historico']

/** Las bandejas que mira el tablero. `historico` se lee solo si lo piden */
const STAGES_VIVAS = ['entrada', 'trabajando', 'salida', 'estado']

const RPA_NAME = /^RPA\d+$/

/** Hasta aquí se lee un archivo de `estado` para mostrarlo */
const MAX_ESTADO_BYTES = 64 * 1024

/** Cuántos archivos de `estado` se abren por robot en cada lectura */
const MAX_ESTADO_ARCHIVOS = 2

/**
 * Cuánto vale una lectura del buzón.
 *
 * En el buzón local no había caché: leer carpetas del disco no le cuesta a
 * nadie. Aquí cada lectura son unas cuantas llamadas a Graph, y la pantalla
 * sondea cada 15 segundos, así que se guarda un momento. Queda por debajo del
 * sondeo para que cada vuelta encuentre la caché vencida y lea de verdad.
 */
const CACHE_MS = Number(process.env.AURPA_BUZON_CACHE_MS ?? 10_000)

let cache = { at: 0, payload: null, enVuelo: null }

/** Lo guardado deja de valer: lo que se acaba de entregar tiene que verse ya */
function invalidar() {
  cache = { at: 0, payload: null, enVuelo: null }
}

function exigirRpa(rpa) {
  if (!RPA_NAME.test(String(rpa ?? ''))) {
    const error = new Error(`Robot desconocido: «${rpa}». Se espera RPA1, RPA2…`)
    error.status = 400

    throw error
  }

  return rpa
}

function exigirEtapa(stage) {
  if (!STAGES.includes(stage)) {
    const error = new Error(
      `Carpeta desconocida: «${stage}». Se espera ${STAGES.join(', ')}.`,
    )
    error.status = 400

    throw error
  }

  return stage
}

/**
 * Un nombre de archivo que no se sale de su carpeta.
 *
 * El nombre llega del navegador: sin esto, un `../../algo` escribiría fuera
 * del buzón. Vale lo mismo aquí que en el buzón de disco.
 */
function exigirNombre(name) {
  const limpio = String(name ?? '').trim()

  if (
    !limpio ||
    limpio === '.' ||
    limpio === '..' ||
    /[\\/]/.test(limpio) ||
    /[\0<>:"|?*]/.test(limpio)
  ) {
    const error = new Error(`Nombre de archivo inválido: «${name}».`)
    error.status = 400

    throw error
  }

  return limpio
}

/** Los archivos de una bandeja. Si la carpeta no está, es como estar vacía */
async function listarBandeja(rpa, stage) {
  try {
    const items = await listChildrenByPath(`${BUZON_PATH}/${rpa}/${stage}`)

    return items
      .filter((item) => item.file)
      .map((item) => ({
        name: item.name,
        size: item.size ?? 0,
        modifiedAt: item.lastModifiedDateTime,
      }))
      .sort((a, b) => b.modifiedAt.localeCompare(a.modifiedAt))
  } catch (error) {
    if (error.status === 404) return []

    throw error
  }
}

/** Lo que el robot dejó escrito en `estado`, tal cual, para mostrarlo */
async function leerEstado(rpa, archivos) {
  const notas = []

  for (const archivo of archivos.slice(0, MAX_ESTADO_ARCHIVOS)) {
    if (archivo.size > MAX_ESTADO_BYTES) {
      notas.push({ ...archivo, text: null })
      continue
    }

    try {
      const buffer = await downloadByPath(
        `${BUZON_PATH}/${rpa}/estado/${archivo.name}`,
      )

      notas.push({ ...archivo, text: buffer.toString('utf8').trim() })
    } catch {
      // Que no se pueda leer una nota no puede tumbar el tablero entero
      notas.push({ ...archivo, text: null })
    }
  }

  return notas
}

/** Los robots que hay, ordenados por su número */
async function listarRobots() {
  try {
    const items = await listChildrenByPath(BUZON_PATH)

    return items
      .filter((item) => item.folder && RPA_NAME.test(item.name))
      .map((item) => item.name)
      .sort((a, b) => Number(a.slice(3)) - Number(b.slice(3)))
  } catch (error) {
    // Todavía no se ha creado el buzón: no es un fallo, es que está vacío
    if (error.status === 404) return []

    throw error
  }
}

async function leerBuzon() {
  const nombres = await listarRobots()
  const rpas = []

  for (const nombre of nombres) {
    const stages = { historico: [] }

    // Las cuatro bandejas vivas de un robot, a la vez. No se lanzan todos los
    // robots en paralelo a propósito: Graph rechaza las ráfagas, y son pocos
    const leidas = await Promise.all(
      STAGES_VIVAS.map((stage) => listarBandeja(nombre, stage)),
    )

    STAGES_VIVAS.forEach((stage, indice) => {
      stages[stage] = leidas[indice]
    })

    rpas.push({
      id: nombre,
      stages,
      estado: await leerEstado(nombre, stages.estado),
      pendientes: stages.entrada.length,
      enCurso: stages.trabajando.length,
      terminados: stages.salida.length,
    })
  }

  return { path: BUZON_PATH, rpas }
}

/**
 * Cómo está el buzón.
 *
 * De una misma lectura se sirve una sola vez a la vez: dos pestañas abiertas
 * comparten la que ya va en camino en vez de disparar el doble contra Graph.
 */
export async function listBuzon() {
  if (cache.payload && Date.now() - cache.at < CACHE_MS) return cache.payload

  cache.enVuelo ??= leerBuzon()
    .then((payload) => {
      cache = { at: Date.now(), payload, enVuelo: null }

      return payload
    })
    .catch((error) => {
      cache.enVuelo = null

      throw error
    })

  return cache.enVuelo
}

/** Crea el robot con sus cinco bandejas si no está */
export async function ensureRpa(rpa) {
  exigirRpa(rpa)

  await ensureFolder(BUZON_PATH, rpa)

  for (const stage of STAGES) {
    await ensureFolder(`${BUZON_PATH}/${rpa}`, stage)
  }

  invalidar()

  return `${BUZON_PATH}/${rpa}`
}

/**
 * Deja un archivo en la `entrada` de un robot.
 *
 * Si ya hay uno con ese nombre no se reemplaza —Graph responde 409 y así se
 * queda—: repartir dos veces la misma base no puede pisar lo que el robot ya
 * tenga en la mano.
 */
export async function deliver(rpa, name, buffer) {
  exigirRpa(rpa)

  const limpio = exigirNombre(name)

  await ensureRpa(rpa)

  const item = await uploadToPath(
    `${BUZON_PATH}/${rpa}/entrada`,
    limpio,
    buffer,
  )

  invalidar()

  return {
    rpa,
    stage: 'entrada',
    name: item?.name ?? limpio,
    size: item?.size ?? buffer.length,
    modifiedAt: item?.lastModifiedDateTime ?? new Date().toISOString(),
    path: `${BUZON_PATH}/${rpa}/entrada/${limpio}`,
  }
}

/** El tipo del archivo, para que el navegador lo baje bien */
function mimeOf(name) {
  const lower = name.toLowerCase()

  if (lower.endsWith('.xlsx')) {
    return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  }

  if (lower.endsWith('.xls')) return 'application/vnd.ms-excel'
  if (lower.endsWith('.csv')) return 'text/csv; charset=utf-8'
  if (lower.endsWith('.json')) return 'application/json; charset=utf-8'
  if (lower.endsWith('.txt')) return 'text/plain; charset=utf-8'

  return 'application/octet-stream'
}

/** Un archivo del buzón, para volver a unir lo que los robots devolvieron */
export async function readBuzonFile(rpa, stage, name) {
  exigirRpa(rpa)
  exigirEtapa(stage)

  const limpio = exigirNombre(name)

  try {
    return {
      name: limpio,
      mimeType: mimeOf(limpio),
      buffer: await downloadByPath(`${BUZON_PATH}/${rpa}/${stage}/${limpio}`),
    }
  } catch (error) {
    if (error.status === 404) {
      const propio = new Error(`No está «${limpio}» en ${rpa}/${stage}.`)
      propio.status = 404

      throw propio
    }

    throw error
  }
}

/**
 * Si el buzón se puede usar.
 *
 * Aquí no hay carpeta que pueda faltar: lo que puede fallar son las
 * credenciales de Azure, y de eso ya avisa `checkConfig()` de graph.mjs. La
 * comprobación de verdad —si la aplicación puede **escribir**— solo se sabe
 * intentándolo, y se ve en el primer reparto.
 */
export function checkBuzonConfig() {
  return []
}
