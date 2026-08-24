import { useCallback, useEffect, useRef, useState } from 'react'

import { fetchOcmLoads } from '../services/ocm'
import type { OcmLoad } from '../services/ocm'
import { useAutoRefresh } from './useAutoRefresh'

export type OcmStatus = 'loading' | 'ready' | 'error'

export interface OcmLoadsData {
  status: OcmStatus
  error: string | null
  /** Las cargas del marcador, de la más reciente a la más antigua */
  loads: OcmLoad[]
  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
}

/**
 * Las cargas de OCM.
 *
 * Va aparte de las carpetas de SharePoint porque no son archivos: son las bases
 * que ya pasaron por el marcador, con su gestión encima. Es lo que se elige en
 * Tipificaciones en vez de bajarlas del panel de OCM.
 */
export function useOcmLoads(): OcmLoadsData {
  const [status, setStatus] = useState<OcmStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [loads, setLoads] = useState<OcmLoad[]>([])
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /** Evita cargas superpuestas y el doble montaje de StrictMode */
  const loadingRef = useRef(false)

  const load = useCallback(async (force = false) => {
    if (loadingRef.current) return

    loadingRef.current = true
    setStatus((previous) => (previous === 'ready' ? 'ready' : 'loading'))
    setError(null)

    try {
      const data = await fetchOcmLoads(force)

      setLoads(data.loads)
      setLastSync(new Date(data.syncedAt))
      setStatus('ready')
    } catch (cause) {
      setError(
        cause instanceof Error
          ? cause.message
          : 'No se pudieron leer las cargas de OCM.',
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
   * La lista se mantiene sola: una carga que acaba de terminar en el marcador
   * tiene que aparecer sin recargar la página. Solo sondea mientras
   * Tipificaciones esté abierto, que es donde vive este hook.
   */
  useAutoRefresh(
    useCallback(() => {
      void load()
    }, [load]),
    { enabled: true },
  )

  return { status, error, loads, lastSync, refresh: load }
}
