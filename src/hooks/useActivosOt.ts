import { useFolderFeed } from './useFolderFeed'
import type { FolderFeed } from './useFolderFeed'

/**
 * Archivos del consolidado de «Activos OT», en SharePoint:
 * `6. BASES DE DATOS/Consolidado/Activos OT`.
 *
 * Es la otra carpeta de la que salen bases para repartir entre los robots, y
 * se trata igual que Base Plana: sale como pestaña en RPA Excel, entra en las
 * carpetas vigiladas de Novedades y está en el menú «Abrir en SharePoint».
 */
export function useActivosOt(): FolderFeed {
  return useFolderFeed({ endpoint: '/api/activos-ot', label: 'Activos OT' })
}
