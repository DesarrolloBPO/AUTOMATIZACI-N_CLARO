import { useCallback, useEffect, useRef, useState } from 'react'

import type { DriveItem } from '../services/graph'
import { useAutoRefresh } from './useAutoRefresh'

export type BasePlanaStatus = 'loading' | 'ready' | 'error'

export interface BasePlanaData {
  status: BasePlanaStatus
  error: string | null
  /** Archivos de la carpeta, del más reciente al más antiguo */
  files: DriveItem[]
  /** Enlace a la carpeta en SharePoint */
  url: string | null
  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
}

/**
 * Archivos de la carpeta «Base Plana» de SharePoint.
 *
 * Va aparte de useSharePoint porque no son envíos: son las bases completas que
 * RPA Excel divide en RPA1, RPA2… y las partes que después vuelve a unir. Si
 * entraran por /api/folders aparecerían en las tablas de envíos del panel.
 */
export function useBasePlana(): BasePlanaData {
  const [status, setStatus] = useState<BasePlanaStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [files, setFiles] = useState<DriveItem[]>([])
  const [url, setUrl] = useState<string | null>(null)
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /** Evita cargas superpuestas y el doble montaje de StrictMode */
  const loadingRef = useRef(false)

  const load = useCallback(async (force = false) => {
    if (loadingRef.current) return

    loadingRef.current = true
    setStatus((previous) => (previous === 'ready' ? 'ready' : 'loading'))
    setError(null)

    try {
      const response = await fetch(
        force ? '/api/base-plana?force=1' : '/api/base-plana',
      )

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
          : 'No se pudo leer la carpeta Base Plana.',
      )
      setStatus('error')
    } finally {
      loadingRef.current = false
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  /**
   * La carpeta se mantiene sola: la base plana que alguien acaba de dejar en
   * SharePoint aparece sin recargar la página. Solo sondea mientras RPA Excel
   * esté abierto, que es donde vive este hook.
   */
  useAutoRefresh(
    useCallback(() => {
      void load()
    }, [load]),
    { enabled: true },
  )

  return { status, error, files, url, lastSync, refresh: load }
}
