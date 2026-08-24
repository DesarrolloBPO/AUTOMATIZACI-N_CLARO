import { useCallback, useEffect, useRef, useState } from 'react'

import { fetchWasapiChats, isoDate } from '../services/wasapi'
import type { WasapiDay } from '../services/wasapi'
import { PlatformNotConfiguredError } from '../services/platformError'
import { useAutoRefresh } from './useAutoRefresh'

export type WasapiStatus = 'loading' | 'ready' | 'error'

export interface WasapiData {
  status: WasapiStatus
  error: string | null
  /** Sin token configurado: no es una falla, es que falta conectarlo */
  notConfigured: boolean
  day: WasapiDay | null
  /** El día que se está viendo, en yyyy-mm-dd */
  date: string
  setDate: (date: string) => void
  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
}

/**
 * Los chats de Wasapi de un día, con el dato de cada uno.
 *
 * Se lee por día porque así es como se trabaja: la operación mira lo de hoy, y
 * de vez en cuando lo de ayer. Cambiar la fecha vuelve a leer.
 */
export function useWasapiChats(): WasapiData {
  const [date, setDate] = useState(() => isoDate(new Date()))

  const [status, setStatus] = useState<WasapiStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [notConfigured, setNotConfigured] = useState(false)
  const [day, setDay] = useState<WasapiDay | null>(null)
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /**
   * Número de la lectura en curso.
   *
   * Cambiar de día mientras la anterior va en camino es normal —se pasa de hoy
   * a ayer y vuelta—, y la que llegue tarde no puede pisar a la última: solo
   * manda la última que se pidió. También cubre el doble montaje de StrictMode.
   */
  const pedidoRef = useRef(0)

  /** El día se lee por referencia: `refresh` no cambia al cambiar la fecha */
  const dateRef = useRef(date)
  dateRef.current = date

  const load = useCallback(async (force = false, defondo = false) => {
    const pedido = ++pedidoRef.current

    /**
     * La lectura de fondo no anuncia que está leyendo.
     *
     * Pasa cada pocos segundos: poner «Leyendo…» cada vez sería un parpadeo
     * constante en una pantalla que ya tiene los datos. Cambiar de día sí lo
     * anuncia, porque ahí lo que se ve dejó de valer.
     */
    setStatus((previous) =>
      defondo && previous === 'ready' ? 'ready' : 'loading',
    )
    setError(null)
    setNotConfigured(false)

    try {
      const data = await fetchWasapiChats(dateRef.current, force)

      // Llegó tarde: ya se pidió otro día
      if (pedido !== pedidoRef.current) return

      setDay(data)
      setLastSync(new Date(data.syncedAt))
      setStatus('ready')
    } catch (cause) {
      if (pedido !== pedidoRef.current) return

      setDay(null)

      if (cause instanceof PlatformNotConfiguredError) {
        setNotConfigured(true)
        setError(cause.message)
      } else {
        setError(
          cause instanceof Error
            ? cause.message
            : 'No se pudieron leer los chats de Wasapi.',
        )
      }

      setStatus('error')
    }
  }, [])

  useEffect(() => {
    void load()
  }, [load, date])

  /**
   * Los chats de hoy se mantienen solos, que es como se trabaja el módulo:
   * queda abierto al lado y tiene que mostrar el chat que acaba de entrar sin
   * que nadie toque nada.
   *
   * Los días pasados no se sondean: ya no cambian, y sondearlos sería pegarle
   * a Wasapi para leer siempre lo mismo.
   */
  useAutoRefresh(
    useCallback(() => {
      void load(false, true)
    }, [load]),
    { enabled: date === isoDate(new Date()) },
  )

  return {
    status,
    error,
    notConfigured,
    day,
    date,
    setDate,
    lastSync,
    refresh: load,
  }
}
