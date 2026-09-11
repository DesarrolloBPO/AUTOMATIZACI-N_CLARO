import { useCallback, useEffect, useMemo, useRef, useState } from 'react'

import { sortSends, toSendRecord } from '../services/sendsFromGraph'
import { fusionarArchivos } from '../services/graph'
import type { CambioEmpujado, DriveItem } from '../services/graph'
import type { FolderChannel, FolderGroup } from '../data/sharepointFolders'
import type { SendRecord } from '../data/sends'

export type SharePointStatus = 'loading' | 'ready' | 'error'

/** Una carpeta tal como la devuelve la API local */
interface ApiFolder {
  id: string
  group: FolderGroup
  channel: FolderChannel
  name: string
  url: string
  files: DriveItem[]
  error: string | null
}

export interface SharePointData {
  status: SharePointStatus
  /**
   * Si hay una relectura a mano en curso. `status` se queda en `'ready'`
   * mientras se releen carpetas ya pintadas —para no vaciar la tabla—, así que
   * es esta bandera la que sabe si el botón «Actualizar» está trabajando.
   *
   * Solo se enciende con `force`: el sondeo de fondo no debe hacer parpadear
   * el botón cada pocos segundos.
   */
  refreshing: boolean
  /** Error general: la API caída o mal configurada */
  error: string | null
  /** Archivos por carpeta, con la clave de SharePointFolder.id */
  filesByFolder: Record<string, DriveItem[]>
  /** Carpetas que fallaron por separado, con su mensaje */
  folderErrors: Record<string, string>
  /** Envíos derivados de los archivos encontrados */
  sends: SendRecord[]
  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
  /** Mete en la tabla los archivos que la API empujó por /api/events */
  aplicarCambios: (cambios: CambioEmpujado[]) => void
  /** Descarga el contenido de un archivo a través de la API */
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>
  /** Sube un archivo a la misma carpeta donde vive otro */
  uploadSibling: (
    itemId: string,
    name: string,
    blob: Blob,
  ) => Promise<UploadedFile>
}

/** Lo que devuelve la API cuando un archivo queda subido */
export interface UploadedFile {
  id: string | null
  name: string
  webUrl: string | null
}

/**
 * Lee las carpetas a través de la API local (server/index.mjs).
 *
 * No hay login: la API se autentica ante Azure como aplicación, con el secreto
 * que vive solo en el servidor. El navegador nunca ve credenciales.
 */
export function useSharePoint(): SharePointData {
  const [status, setStatus] = useState<SharePointStatus>('loading')
  const [refreshing, setRefreshing] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [folders, setFolders] = useState<ApiFolder[]>([])
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /** Evita cargas superpuestas y el doble montaje de StrictMode */
  const loadingRef = useRef(false)

  /**
   * Una lectura que se pidió mientras había otra en curso.
   *
   * Antes se descartaba y no se perdía nada: la pedía el sondeo, que vuelve a
   * los pocos segundos. Ahora también la pide el aviso de la API, que llega
   * una sola vez —cuando entra el archivo—, así que se guarda y se repite al
   * terminar la que iba.
   */
  const pendingRef = useRef<{ force: boolean } | null>(null)

  const load = useCallback(async function cargar(force = false) {
    if (loadingRef.current) {
      // Si cualquiera de las dos iba a la fuerza, la que se repite también
      pendingRef.current = {
        force: force || (pendingRef.current?.force ?? false),
      }

      return
    }

    loadingRef.current = true
    if (force) setRefreshing(true)
    setStatus((previous) => (previous === 'ready' ? 'ready' : 'loading'))
    setError(null)

    try {
      const response = await fetch(force ? '/api/folders?force=1' : '/api/folders')

      if (!response.ok) {
        const body = await response.json().catch(() => null)

        throw new Error(
          body?.error ?? `La API respondió ${response.status}.`,
        )
      }

      const data = (await response.json()) as {
        folders: ApiFolder[]
        syncedAt: string
      }

      setFolders(data.folders)
      setLastSync(new Date(data.syncedAt))
      setStatus('ready')
    } catch (cause) {
      setError(
        cause instanceof Error
          ? `${cause.message} ¿Está corriendo la API? (npm run dev)`
          : 'No se pudo conectar con la API.',
      )
      setStatus('error')
    } finally {
      loadingRef.current = false
      if (force) setRefreshing(false)

      const pending = pendingRef.current

      pendingRef.current = null

      if (pending) void cargar(pending.force)
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  /**
   * Mete en la tabla lo que la API acaba de empujar por /api/events.
   *
   * No se vuelve a pedir nada: el archivo llegó entero dentro del aviso, así
   * que pintarlo no cuesta ni una vuelta más. La lectura de fondo, que sigue
   * cayendo cada 15 segundos, es la que reconcilia lo que haya pasado por
   * fuera —un archivo borrado desde SharePoint, por ejemplo—.
   */
  const aplicarCambios = useCallback((cambios: CambioEmpujado[]) => {
    if (!cambios.length) return

    setFolders((previas) =>
      previas.map((folder) => {
        const propios = cambios.filter(
          (cambio) => cambio.folderId === folder.id,
        )

        return propios.length
          ? { ...folder, files: fusionarArchivos(folder.files, propios) }
          : folder
      }),
    )

    // Con la hora nueva, el panel vuelve a cruzar los envíos contra RealBot e
    // Inalambria, igual que cuando la hora la traía una lectura
    setLastSync(new Date())
  }, [])

  const fetchFileBuffer = useCallback(async (itemId: string) => {
    const response = await fetch(
      `/api/files/${encodeURIComponent(itemId)}/content`,
    )

    if (!response.ok) {
      const body = await response.json().catch(() => null)

      throw new Error(body?.error ?? 'No se pudo descargar el archivo.')
    }

    return response.arrayBuffer()
  }, [])

  const uploadSibling = useCallback(
    async (itemId: string, name: string, blob: Blob) => {
      const response = await fetch(
        `/api/files/${encodeURIComponent(itemId)}/siblings` +
          `?name=${encodeURIComponent(name)}`,
        { method: 'POST', body: blob },
      )

      const body = await response.json().catch(() => null)

      if (!response.ok) {
        throw new Error(body?.error ?? 'No se pudo subir el archivo.')
      }

      return body as UploadedFile
    },
    [],
  )

  const filesByFolder = useMemo(() => {
    return Object.fromEntries(
      folders.map((folder) => [folder.id, folder.files]),
    )
  }, [folders])

  const folderErrors = useMemo(() => {
    return Object.fromEntries(
      folders
        .filter((folder) => folder.error)
        .map((folder) => [folder.id, folder.error as string]),
    )
  }, [folders])

  const sends = useMemo(() => {
    const records = folders.flatMap((folder) =>
      folder.files.map((item) =>
        toSendRecord(item, {
          id: folder.id,
          channel: folder.channel,
          group: folder.group,
          name: folder.name,
          path: '',
          drivePath: '',
          url: folder.url,
        }),
      ),
    )

    return sortSends(records)
  }, [folders])

  return {
    status,
    refreshing,
    error,
    filesByFolder,
    folderErrors,
    sends,
    lastSync,
    refresh: load,
    aplicarCambios,
    fetchFileBuffer,
    uploadSibling,
  }
}
