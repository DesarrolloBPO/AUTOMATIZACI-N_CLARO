import { useEffect, useRef } from 'react'

/**
 * Cada cuánto se vuelve a pedir la lectura, en milisegundos.
 *
 * Va emparejado con la caché de la API (`API_CACHE_MS`), que es **más corta a
 * propósito**: si las dos fueran iguales, un sondeo podría caer justo dentro de
 * la ventana de la caché y lo nuevo tardaría hasta dos vueltas en aparecer. Con
 * la caché por debajo, cada sondeo la encuentra vencida y relee de verdad, así
 * que un envío que entra se ve en este intervalo o menos.
 *
 * Se puede mover sin tocar código con `VITE_REFRESH_MS` en el `.env`. Bajarlo
 * mucho no hace daño —la caché de la API frena las lecturas de más— pero sí
 * gasta viajes al servidor local para nada.
 */
const DEFAULT_INTERVAL_MS = Number(import.meta.env.VITE_REFRESH_MS ?? 15_000)

/**
 * Cuánto tiene que pasar para atender un regreso a la pestaña.
 *
 * Volver a la ventana dispara `visibilitychange` y `focus` casi a la vez, y
 * alt-tabear seguido dispararía una ráfaga. Con esto, dos regresos seguidos
 * cuentan como uno.
 */
const MIN_GAP_MS = 3_000

interface Options {
  enabled: boolean
  intervalMs?: number
}

/**
 * Mantiene la pantalla al día sola, sin que nadie toque «Actualizar».
 *
 * Sondea cada pocos segundos, se calla mientras la pestaña está en segundo
 * plano —no tiene sentido leer para nadie— y lee de inmediato al volver a ella,
 * que es cuando el usuario quiere ver lo de ahora.
 *
 * Lo usan todos los módulos que miran algo vivo: el panel, los chats de Wasapi,
 * las cargas de OCM y la carpeta de bases planas. La lectura de fondo va sin
 * `force`, así que la caché de la API sigue mandando cuánto se lee de verdad.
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
