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
