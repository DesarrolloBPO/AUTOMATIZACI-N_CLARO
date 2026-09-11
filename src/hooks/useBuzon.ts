import { useCallback, useEffect, useRef, useState } from 'react'

import { fetchBuzon } from '../services/buzon'
import type { BuzonRpa } from '../services/buzon'
import { useAutoRefresh } from './useAutoRefresh'

export type BuzonStatus = 'loading' | 'ready' | 'error'

export interface BuzonState {
  status: BuzonStatus
  error: string | null
  /** Los robots que hay en el buzón, RPA1, RPA2…, en orden */
  rpas: BuzonRpa[]
  /** La carpeta del buzón, tal como la ve el servidor */
  path: string | null
  lastSync: Date | null
  refresh: () => Promise<void>
}

/**
 * Cómo está el buzón de los robots: qué espera en cada `entrada`, qué tienen
 * abierto y qué devolvieron.
 *
 * Se mantiene solo mientras RPA Excel esté abierto, que es donde vive: después
 * de repartir una base uno se queda mirando esta pantalla a ver si los robots
 * la tomaron, y esa es justo la información que tiene que moverse sola.
 */
export function useBuzon(): BuzonState {
  const [status, setStatus] = useState<BuzonStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [rpas, setRpas] = useState<BuzonRpa[]>([])
  const [path, setPath] = useState<string | null>(null)
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /** Evita lecturas superpuestas y el doble montaje de StrictMode */
  const loadingRef = useRef(false)

  const load = useCallback(async () => {
    if (loadingRef.current) return

    loadingRef.current = true
    setStatus((previous) => (previous === 'ready' ? 'ready' : 'loading'))

    try {
      const data = await fetchBuzon()

      setRpas(data.rpas)
      setPath(data.path)
      setLastSync(new Date(data.syncedAt))
      setError(null)
      setStatus('ready')
    } catch (cause) {
      setError(
        cause instanceof Error
          ? `${cause.message} ¿Está corriendo la API? (npm run dev)`
          : 'No se pudo leer el buzón de los robots.',
      )
      setStatus('error')
    } finally {
      loadingRef.current = false
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load])

  useAutoRefresh(
    useCallback(() => {
      void load()
    }, [load]),
    { enabled: true },
  )

  return { status, error, rpas, path, lastSync, refresh: load }
}
