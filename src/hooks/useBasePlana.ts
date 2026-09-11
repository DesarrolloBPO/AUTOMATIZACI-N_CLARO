import { useFolderFeed } from './useFolderFeed'
import type { FolderFeed, FolderFeedStatus } from './useFolderFeed'

export type BasePlanaStatus = FolderFeedStatus
export type BasePlanaData = FolderFeed

/**
 * Archivos de la carpeta «Base Plana» de SharePoint.
 *
 * Va aparte de useSharePoint porque no son envíos: son las bases completas que
 * RPA Excel divide en RPA1, RPA2… y las partes que después vuelve a unir. Si
 * entraran por /api/folders aparecerían en las tablas de envíos del panel.
 *
 * Todo lo que hace vive en useFolderFeed, que es exactamente lo que hace falta
 * también para Activos OT: la única diferencia entre las dos carpetas es de
 * qué ruta se leen.
 */
export function useBasePlana(): BasePlanaData {
  return useFolderFeed({ endpoint: '/api/base-plana', label: 'Base Plana' })
}
