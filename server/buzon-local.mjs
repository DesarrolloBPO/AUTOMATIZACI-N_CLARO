import { accessSync, constants } from 'node:fs'
import { mkdir, readdir, readFile, stat, writeFile } from 'node:fs/promises'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * El buzón de los robots en una carpeta: AuRPA_Buzon.
 *
 * Es uno de los dos modos —el otro es `buzon-sharepoint.mjs`—, y `buzon.mjs`
 * elige cuál corre. Este sirve cuando el buzón es una carpeta que todos los
 * equipos ven: una compartida por red, o una sincronizada.
 *
 * Es el paso siguiente a RPA Excel. RPA Excel parte la base en RPA1, RPA2…, y
 * cada parte se deja en la carpeta `entrada` del robot al que le toca. De ahí
 * en adelante el buzón lo mueve el propio robot:
 *
 *     entrada  →  trabajando  →  salida        (y `historico` cuando cierra)
 *
 * `estado` es donde el robot cuenta cómo va, en archivos de texto o .json que
 * aquí se leen tal cual para mostrarlos en la pantalla.
 *
 * No hay base de datos ni cola: son carpetas. Es a propósito, porque los robots
 * corren en otros equipos y lo único que comparten con esta aplicación es una
 * carpeta de red.
 */

const here = dirname(fileURLToPath(import.meta.url))

/** Raíz del proyecto, un nivel arriba de server/ */
const PROJECT_ROOT = resolve(here, '..')

/**
 * Dónde está el buzón.
 *
 * Por defecto la carpeta del proyecto, que es donde vive mientras todo corre
 * en el mismo equipo. Cuando los robots pasen a otras máquinas basta apuntar
 * AURPA_BUZON_PATH a la carpeta compartida (\\SERVIDOR\AuRPA_Buzon) sin tocar
 * nada más.
 */
export const BUZON_PATH = process.env.AURPA_BUZON_PATH
  ? resolve(process.env.AURPA_BUZON_PATH)
  : join(PROJECT_ROOT, 'AuRPA_Buzon')

/** Las carpetas de cada robot, en el orden en que las recorre un archivo */
export const STAGES = ['entrada', 'trabajando', 'salida', 'estado', 'historico']

/** Solo RPA seguido de un número: es lo que se acepta como nombre de robot */
const RPA_NAME = /^RPA\d+$/

/** Hasta aquí se lee un archivo de `estado` para mostrarlo en la pantalla */
const MAX_ESTADO_BYTES = 64 * 1024

/**
 * Un nombre de archivo que no se sale de su carpeta.
 *
 * El nombre llega del navegador, así que no puede traer separadores ni «..»:
 * sin esto, un `../../.env` escribiría fuera del buzón.
 */
function safeName(name) {
  const clean = String(name ?? '').trim()

  if (!clean || clean === '.' || clean === '..') return null
  if (/[\\/]/.test(clean)) return null
  if (/[\0<>:"|?*]/.test(clean)) return null

  return clean
}

/** Valida el nombre del robot y devuelve su carpeta */
export function rpaDir(rpa) {
  if (!RPA_NAME.test(String(rpa ?? ''))) {
    const error = new Error(`Robot desconocido: «${rpa}». Se espera RPA1, RPA2…`)
    error.status = 400

    throw error
  }

  return join(BUZON_PATH, rpa)
}

/** Valida la etapa y devuelve la carpeta del robot dentro del buzón */
export function stageDir(rpa, stage) {
  if (!STAGES.includes(stage)) {
    const error = new Error(
      `Carpeta desconocida: «${stage}». Se espera ${STAGES.join(', ')}.`,
    )
    error.status = 400

    throw error
  }

  return join(rpaDir(rpa), stage)
}

/** Crea el robot con sus cinco carpetas si todavía no existe */
export async function ensureRpa(rpa) {
  const base = rpaDir(rpa)

  for (const stage of STAGES) {
    await mkdir(join(base, stage), { recursive: true })
  }

  return base
}

/** Los archivos de una carpeta, del más reciente al más antiguo */
async function listStage(dir) {
  let entries

  try {
    entries = await readdir(dir, { withFileTypes: true })
  } catch (cause) {
    // La carpeta puede no existir todavía: es lo mismo que estar vacía
    if (cause.code === 'ENOENT') return []

    throw cause
  }

  const files = []

  for (const entry of entries) {
    if (!entry.isFile()) continue

    const info = await stat(join(dir, entry.name))

    files.push({
      name: entry.name,
      size: info.size,
      modifiedAt: info.mtime.toISOString(),
    })
  }

  return files.sort((a, b) => b.modifiedAt.localeCompare(a.modifiedAt))
}

/**
 * Lo que el robot dejó escrito en `estado`.
 *
 * No hay un formato pactado —cada robot escribe lo suyo—, así que se entrega el
 * texto tal cual y la pantalla lo muestra. Lo que pase de MAX_ESTADO_BYTES se
 * corta: esto es para un renglón de estado, no para un log entero.
 */
async function readEstado(dir, files) {
  const notes = []

  for (const file of files.slice(0, 5)) {
    if (file.size > MAX_ESTADO_BYTES) {
      notes.push({ ...file, text: null })
      continue
    }

    try {
      const text = await readFile(join(dir, file.name), 'utf8')

      notes.push({ ...file, text: text.trim() })
    } catch {
      notes.push({ ...file, text: null })
    }
  }

  return notes
}

/** Los robots que hay hoy en el buzón, ordenados por su número */
async function listRpaNames() {
  let entries

  try {
    entries = await readdir(BUZON_PATH, { withFileTypes: true })
  } catch (cause) {
    if (cause.code === 'ENOENT') return []

    throw cause
  }

  return entries
    .filter((entry) => entry.isDirectory() && RPA_NAME.test(entry.name))
    .map((entry) => entry.name)
    .sort((a, b) => Number(a.slice(3)) - Number(b.slice(3)))
}

/**
 * Cómo está el buzón: cada robot con lo que tiene en cada carpeta.
 *
 * Se lee entero en cada llamada, sin caché: son carpetas locales (o de red) y
 * cuesta milisegundos, mientras que un archivo que ya entró y no se ve todavía
 * hace dudar de si el robot lo tomó.
 */
export async function listBuzon() {
  const names = await listRpaNames()
  const rpas = []

  for (const name of names) {
    const stages = {}

    for (const stage of STAGES) {
      stages[stage] = await listStage(join(BUZON_PATH, name, stage))
    }

    rpas.push({
      id: name,
      stages,
      estado: await readEstado(join(BUZON_PATH, name, 'estado'), stages.estado),
      pendientes: stages.entrada.length,
      enCurso: stages.trabajando.length,
      terminados: stages.salida.length,
    })
  }

  return { path: BUZON_PATH, rpas }
}

/**
 * Deja un archivo en la `entrada` de un robot.
 *
 * Si ya hay uno con ese nombre no se reemplaza, igual que en la app de
 * escritorio: repartir dos veces la misma base no puede pisar lo que el robot
 * ya esté trabajando. El robot se crea si hace falta, que es lo que pasa al
 * dividir en más partes de las que había.
 */
export async function deliver(rpa, name, buffer) {
  const clean = safeName(name)

  if (!clean) {
    const error = new Error(`Nombre de archivo inválido: «${name}».`)
    error.status = 400

    throw error
  }

  await ensureRpa(rpa)

  const target = join(stageDir(rpa, 'entrada'), clean)

  try {
    // wx falla si el archivo ya está: es la comprobación y la escritura en un
    // solo paso, sin la ventana que deja un existsSync() antes de escribir
    await writeFile(target, buffer, { flag: 'wx' })
  } catch (cause) {
    if (cause.code === 'EEXIST') {
      const error = new Error('Ya hay un archivo con ese nombre en la entrada.')
      error.status = 409

      throw error
    }

    throw cause
  }

  const info = await stat(target)

  return {
    rpa,
    stage: 'entrada',
    name: clean,
    size: info.size,
    modifiedAt: info.mtime.toISOString(),
    path: target,
  }
}

/** El tipo del archivo, para que el navegador lo abra o lo baje bien */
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
  const clean = safeName(name)

  if (!clean) {
    const error = new Error(`Nombre de archivo inválido: «${name}».`)
    error.status = 400

    throw error
  }

  const target = join(stageDir(rpa, stage), clean)

  try {
    return { name: clean, mimeType: mimeOf(clean), buffer: await readFile(target) }
  } catch (cause) {
    if (cause.code === 'ENOENT') {
      const error = new Error(`No está «${clean}» en ${rpa}/${stage}.`)
      error.status = 404

      throw error
    }

    throw cause
  }
}

/**
 * Si el buzón se puede usar. A diferencia de las demás integraciones aquí no
 * hay credenciales que falten: lo único que puede fallar es la carpeta, que no
 * esté o que no se pueda escribir en ella —lo típico cuando AURPA_BUZON_PATH
 * apunta a una ruta de red que no está montada—.
 */
export function checkBuzonConfig() {
  try {
    accessSync(BUZON_PATH, constants.W_OK)

    return []
  } catch {
    return [`No se puede escribir en el buzón: ${BUZON_PATH}`]
  }
}
