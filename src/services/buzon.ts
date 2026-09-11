/**
 * El buzón de los robots, visto desde el navegador.
 *
 * Lo de verdad —crear carpetas, escribir los archivos— lo hace la API local
 * (server/buzon.mjs): el navegador no puede tocar el disco. Aquí solo está la
 * forma de los datos y las llamadas a /api/buzon.
 *
 * El recorrido de un archivo lo lleva el propio robot:
 *
 *     entrada  →  trabajando  →  salida        (y `historico` al cerrar)
 *
 * Esta aplicación solo pone lo que entra —las partes que sale de dividir— y
 * lee lo que quedó en `salida` para volver a unirlo.
 */

import type { RpaSource } from '../hooks/useRpaExcel'

/** Las carpetas que tiene cada robot dentro del buzón */
export const BUZON_STAGES = [
  'entrada',
  'trabajando',
  'salida',
  'estado',
  'historico',
] as const

export type BuzonStage = (typeof BUZON_STAGES)[number]

/** Un archivo del buzón */
export interface BuzonFile {
  name: string
  size: number
  modifiedAt: string
}

/** Un archivo de `estado`, con lo que el robot dejó escrito adentro */
export interface BuzonNote extends BuzonFile {
  /** null cuando es muy grande o no se pudo leer como texto */
  text: string | null
}

/** Un robot con lo que tiene en cada carpeta */
export interface BuzonRpa {
  /** RPA1, RPA2… */
  id: string
  stages: Record<BuzonStage, BuzonFile[]>
  estado: BuzonNote[]
  /** Lo que espera en la entrada */
  pendientes: number
  /** Lo que el robot tiene abierto ahora */
  enCurso: number
  /** Lo que ya devolvió */
  terminados: number
}

export interface BuzonData {
  /** Ruta de la carpeta, para mostrarla y poder abrirla */
  path: string
  rpas: BuzonRpa[]
  syncedAt: string
}

/** El error de la API, que trae el motivo en el cuerpo */
async function fail(response: Response) {
  const body = (await response.json().catch(() => null)) as {
    error?: string
  } | null

  return new Error(body?.error ?? `La API respondió ${response.status}.`)
}

/** Cómo está el buzón ahora mismo */
export async function fetchBuzon(): Promise<BuzonData> {
  const response = await fetch('/api/buzon')

  if (!response.ok) throw await fail(response)

  return (await response.json()) as BuzonData
}

/**
 * Deja una parte en la entrada de un robot.
 *
 * Si ya hay un archivo con ese nombre la API responde 409 y no lo reemplaza:
 * dividir dos veces la misma base no puede pisar lo que el robot ya tomó.
 */
export async function deliverToRpa(rpa: string, name: string, blob: Blob) {
  const response = await fetch(
    `/api/buzon/${encodeURIComponent(rpa)}/entrada?name=${encodeURIComponent(name)}`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/octet-stream' },
      body: blob,
    },
  )

  if (!response.ok) throw await fail(response)

  return (await response.json()) as BuzonFile & { rpa: string; stage: string }
}

/** Baja un archivo del buzón, para poder unir lo que los robots devolvieron */
export async function fetchBuzonBuffer(
  rpa: string,
  stage: BuzonStage,
  name: string,
): Promise<ArrayBuffer> {
  const response = await fetch(
    `/api/buzon/${encodeURIComponent(rpa)}/${encodeURIComponent(stage)}/` +
      `${encodeURIComponent(name)}/content`,
  )

  if (!response.ok) throw await fail(response)

  return await response.arrayBuffer()
}

/** El robot al que le toca la parte número `index` (0 es RPA1) */
export function rpaFor(index: number) {
  return `RPA${index + 1}`
}

/**
 * Un archivo del buzón como origen para dividir o unir.
 *
 * La clave lleva el robot y la carpeta porque el nombre no basta: la misma
 * parte se llama igual en `entrada` y en `salida`, y no son el mismo archivo.
 */
export function buzonSource(
  rpa: string,
  stage: BuzonStage,
  file: BuzonFile,
): RpaSource {
  return {
    key: `buzon:${rpa}:${stage}:${file.name}`,
    name: file.name,
    itemId: null,
    size: file.size,
    buzon: { rpa, stage },
  }
}
