import { useCallback, useEffect, useRef, useState } from 'react'

import { fusionarArchivos } from '../services/graph'
import type { CambioEmpujado, DriveItem } from '../services/graph'
import { useAutoRefresh } from './useAutoRefresh'

export type FolderFeedStatus = 'loading' | 'ready' | 'error'

export interface FolderFeed {
  status: FolderFeedStatus
  error: string | null
  /** Archivos de la carpeta, del más reciente al más antiguo */
  files: DriveItem[]
  /** Enlace a la carpeta en SharePoint */
  url: string | null
  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
  /** Mete en la lista los archivos que la API empujó por /api/events */
  aplicarCambios: (cambios: CambioEmpujado[]) => void
}

interface Options {
  /** Ruta de la API que devuelve la carpeta, como `/api/base-plana` */
  endpoint: string
  /** Cómo se llama la carpeta, para lo que se le dice al usuario */
  label: string
}

/**
 * Una carpeta de SharePoint que va por su lado, fuera de las de canal.
 *
 * Hoy son dos y se leen igual: **Base Plana** y el consolidado de **Activos
 * OT**. Las dos son de donde RPA Excel toma lo que divide, y a las dos vuelve
 * lo que se une. No entran por /api/folders a propósito: si lo hicieran,
 * aparecerían en las tablas de envíos del panel, que no es lo que son.
 *
 * Cada una trae su propia ruta de API; lo demás —el sondeo, el aviso empujado,
 * el manejo del error— es idéntico, y por eso vive aquí una sola vez.
 */
export function useFolderFeed({ endpoint, label }: Options): FolderFeed {
  const [status, setStatus] = useState<FolderFeedStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [files, setFiles] = useState<DriveItem[]>([])
  const [url, setUrl] = useState<string | null>(null)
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

  const load = useCallback(
    async function cargar(force = false) {
      if (loadingRef.current) {
        // Si cualquiera de las dos iba a la fuerza, la que se repite también
        pendingRef.current = {
          force: force || (pendingRef.current?.force ?? false),
        }

        return
      }

      loadingRef.current = true
      setStatus((previous) => (previous === 'ready' ? 'ready' : 'loading'))
      setError(null)

      try {
        const response = await fetch(force ? `${endpoint}?force=1` : endpoint)

        if (!response.ok) {
          const body = await response.json().catch(() => null)

          throw new Error(body?.error ?? `La API respondió ${response.status}.`)
        }

        const data = (await response.json()) as {
          files: DriveItem[]
          url: string
          syncedAt: string
        }

        setFiles(data.files)
        setUrl(data.url)
        setLastSync(new Date(data.syncedAt))
        setStatus('ready')
      } catch (cause) {
        setError(
          cause instanceof Error
            ? `${cause.message} ¿Está corriendo la API? (npm run dev)`
            : `No se pudo leer la carpeta ${label}.`,
        )
        setStatus('error')
      } finally {
        loadingRef.current = false

        const pending = pendingRef.current

        pendingRef.current = null

        if (pending) void cargar(pending.force)
      }
    },
    [endpoint, label],
  )

  useEffect(() => {
    void load()
  }, [load])

  /**
   * La carpeta se mantiene sola: lo que alguien acaba de dejar en SharePoint
   * aparece sin recargar la página.
   */
  useAutoRefresh(
    useCallback(() => {
      void load()
    }, [load]),
    { enabled: true },
  )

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

    setFiles((previas) => fusionarArchivos(previas, cambios))
    setLastSync(new Date())
  }, [])

  return { status, error, files, url, lastSync, refresh: load, aplicarCambios }
}
