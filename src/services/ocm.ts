import type { SheetData } from './workbook'

/**
 * Cargas de OCM leídas a través de la API local.
 *
 * Una carga es una base que la operación subió al marcador. Sus registros ya
 * vienen gestionados —con la tipificación con la que el asesor los cerró—, que
 * es justo lo que compara Tipificaciones. Antes había que bajarlos del panel de
 * OCM y volverlos a subir aquí; ahora se leen directo.
 */

export interface OcmLoad {
  idload: number
  /** El «skill» del marcador. Va en la consulta que pide los registros */
  skilldef: string
  code: string
  /** El nombre de la base, el mismo que tiene en SharePoint */
  name: string
  campaign: string
  /** yyyy-mm-dd */
  date: string
  /** 1 mientras el marcador la está trabajando */
  active: number
}

async function ocmJson<T>(path: string): Promise<T> {
  const response = await fetch(path)

  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as {
      error?: string
    } | null

    throw new Error(body?.error ?? `OCM respondió ${response.status}.`)
  }

  return (await response.json()) as T
}

export async function fetchOcmLoads(force = false): Promise<{
  loads: OcmLoad[]
  syncedAt: string
}> {
  return ocmJson(force ? '/api/ocm/loads?force=1' : '/api/ocm/loads')
}

/**
 * Los registros de una carga, ya como hoja.
 *
 * Llegan con encabezados y filas para que Tipificaciones no distinga entre esto
 * y un Excel arrastrado desde el equipo: las dos cosas terminan siendo un
 * `SheetData`.
 */
export async function fetchOcmRecords(load: OcmLoad): Promise<SheetData> {
  const data = await ocmJson<{ headers: string[]; rows: unknown[][] }>(
    `/api/ocm/loads/${encodeURIComponent(load.idload)}/records` +
      `?skill=${encodeURIComponent(load.skilldef)}`,
  )

  return {
    // La hoja se llama como la carga, que es lo que se ve en la lista
    sheetName: load.name,
    headers: data.headers,
    rows: data.rows,
  }
}
