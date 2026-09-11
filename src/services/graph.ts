/**
 * Tipos de lo que devuelve Microsoft Graph.
 *
 * Las llamadas a Graph las hace la API local (server/graph.mjs), no el
 * navegador: el secreto de Azure no puede salir del servidor. Aquí solo queda
 * la forma de los datos que llegan por /api/folders.
 */

/** Archivo o carpeta de una biblioteca de SharePoint */
export interface DriveItem {
  id: string
  name: string
  size?: number
  webUrl: string
  lastModifiedDateTime: string
  createdDateTime?: string
  lastModifiedBy?: {
    user?: {
      displayName?: string
    }
  }
  file?: {
    mimeType?: string
  }
  folder?: {
    childCount?: number
  }
}

/** Un archivo que la API vio cambiar y empujó por /api/events */
export interface CambioEmpujado {
  /** El id de la carpeta vigilada, o 'BASE-PLANA' */
  folderId: string
  eliminado: boolean
  item: DriveItem
}

/**
 * Mete lo que empujó la API en una lista ya leída, del más reciente al más
 * antiguo, que es como la ordena Graph.
 *
 * Es la misma cuenta que hace la API sobre lo que tiene guardado. Se repite
 * aquí porque la pantalla no vuelve a preguntar: pinta con lo que le llegó por
 * el aviso, y la lectura de fondo reconcilia después.
 */
export function fusionarArchivos(
  files: DriveItem[],
  cambios: CambioEmpujado[],
): DriveItem[] {
  const tocados = new Set(cambios.map((cambio) => cambio.item.id))
  const lista = files.filter((file) => !tocados.has(file.id))

  for (const cambio of cambios) {
    // Lo borrado ya salió con el filtro; de lo demás, solo archivos
    if (!cambio.eliminado && cambio.item.file) lista.push(cambio.item)
  }

  return lista.sort((a, b) =>
    b.lastModifiedDateTime.localeCompare(a.lastModifiedDateTime),
  )
}
