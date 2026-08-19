import { useEffect, useRef } from 'react'

/**
 * Cada cuánto se vuelve a pedir la lectura, en milisegundos.
 *
 * Va emparejado con la caché de la API (`API_CACHE_MS`, un minuto): dentro de
 * esa ventana la petición se responde con lo que ya está en memoria, así que
 * sondear más seguido no lee SharePoint más veces, solo gasta viajes al
 * servidor local.
 */
const DEFAULT_INTERVAL_MS = 60_000

/**
 * Cuánto tiene que pasar para atender un regreso a la pestaña.
 *
 * Volver a la ventana dispara `visibilitychange` y `focus` casi a la vez, y
 * alt-tabear seguido dispararía una ráfaga. Con esto, dos regresos seguidos
 * cuentan como uno.
 */
const MIN_GAP_MS = 10_000

interface Options {
  enabled: boolean
  intervalMs?: number
}

/**
 * Mantiene la pantalla al día sola, sin que nadie toque «Actualizar».
 *
 * Sondea cada minuto, se calla mientras la pestaña está en segundo plano —no
 * tiene sentido leer para nadie— y lee de inmediato al volver a ella, que es
 * cuando el usuario quiere ver lo de ahora.
 *
 * `refresh` puede cambiar en cada render sin reiniciar el temporizador: se lee
 * por referencia.
 */
export function useAutoRefresh(
  refresh: () => void,
  { enabled, intervalMs = DEFAULT_INTERVAL_MS }: Options,
) {
  const refreshRef = useRef(refresh)
  refreshRef.current = refresh

  /** Cuándo se pidió la última lectura, para no encimarlas */
  const lastRun = useRef(0)

  useEffect(() => {
    if (!enabled) return

    const run = () => {
      const now = Date.now()

      if (now - lastRun.current < MIN_GAP_MS) return

      lastRun.current = now
      refreshRef.current()
    }

    const tick = () => {
      // En segundo plano el navegador ya frena los temporizadores; esto evita
      // además la ráfaga acumulada al volver
      if (document.hidden) return

      run()
    }

    const onBack = () => {
      if (!document.hidden) run()
    }

    const timer = window.setInterval(tick, intervalMs)

    document.addEventListener('visibilitychange', onBack)
    window.addEventListener('focus', onBack)

    return () => {
      window.clearInterval(timer)
      document.removeEventListener('visibilitychange', onBack)
      window.removeEventListener('focus', onBack)
    }
  }, [enabled, intervalMs])
}
