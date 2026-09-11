import { useEffect, useRef, useState } from 'react'

import type { CambioEmpujado } from '../services/graph'

/**
 * Escucha los avisos de la API: qué carpeta de SharePoint acaba de cambiar.
 *
 * La pantalla se mantenía al día sondeando cada 15 segundos, y con la caché de
 * la API por medio un archivo tardaba hasta media vuelta larga en aparecer.
 * Ahora la API vigila la biblioteca con el delta de Graph y empuja el archivo
 * por aquí, entero: quien escucha lo pinta sin volver a pedir nada.
 *
 * Es un `EventSource`, que reconecta solo: al reiniciar la API la conexión se
 * cae y vuelve sin que nadie recargue la página. El sondeo sigue en su sitio
 * como respaldo, por si el aviso no llega.
 */
export function useSharePointEvents(
  onCambio: (cambios: CambioEmpujado[]) => void,
) {
  const [conectado, setConectado] = useState(false)

  /** Se lee por referencia: que cambie no tiene por qué reabrir la conexión */
  const onCambioRef = useRef(onCambio)
  onCambioRef.current = onCambio

  useEffect(() => {
    const source = new EventSource('/api/events')

    source.addEventListener('open', () => setConectado(true))

    source.addEventListener('cambio', (event) => {
      try {
        const data = JSON.parse((event as MessageEvent).data) as {
          cambios?: CambioEmpujado[]
        }

        onCambioRef.current(data.cambios ?? [])
      } catch {
        // Aviso ilegible —la API a medio reiniciar, típicamente—: no vale la
        // pena tumbar la pantalla, que el sondeo trae lo mismo en un momento
      }
    })

    source.addEventListener('error', () => setConectado(false))

    return () => source.close()
  }, [])

  return conectado
}
