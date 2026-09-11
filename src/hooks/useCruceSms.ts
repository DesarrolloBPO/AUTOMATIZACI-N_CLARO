import { useEffect, useMemo, useRef, useState } from 'react'

import { basesDeSms, sumarBase } from '../services/cruceSms'
import type { BaseFallida, OrigenSms } from '../services/cruceSms'
import { readAllPhonesOf } from '../services/workbook'
import type { SendRecord } from '../data/sends'

export type CruceStatus = 'loading' | 'ready' | 'error'

export interface CruceSms {
  status: CruceStatus
  /** Falló la lectura entera, no una base suelta */
  error: string | null
  /** Las bases que se cruzaron, de la más reciente a la más vieja */
  bases: SendRecord[]
  /** Las que no se pudieron leer: sus números no entraron al cruce */
  fallidas: BaseFallida[]
  /** Teléfono de diez dígitos → la base de SMS en la que salió */
  origenes: Map<string, OrigenSms>
}

/**
 * Los números que salieron por SMS en los días que explican un día de chats.
 *
 * Las bases viven en SharePoint y hay que bajarlas para leerles los números, así
 * que lo bajado se guarda por archivo mientras la pantalla siga abierta: pasar
 * de hoy a ayer y volver no vuelve a pedir el mismo archivo, y el sondeo de
 * Wasapi —que cambia `sends` cada pocos segundos— tampoco.
 */
export function useCruceSms(
  date: string,
  sends: SendRecord[],
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>,
): CruceSms {
  const bases = useMemo(() => basesDeSms(sends, date), [sends, date])

  /**
   * Qué archivos hay que leer.
   *
   * `sends` se rearma en cada lectura de SharePoint aunque no haya cambiado
   * nada, y con él como dependencia el cruce se rehacía solo cada pocos
   * segundos. Lo que importa es cuáles son los archivos, no el arreglo.
   */
  const clave = useMemo(() => bases.map((base) => base.id).join('|'), [bases])

  const [status, setStatus] = useState<CruceStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [origenes, setOrigenes] = useState<Map<string, OrigenSms>>(() => new Map())
  const [fallidas, setFallidas] = useState<BaseFallida[]>([])

  /** Los números ya leídos de cada archivo, por id de SharePoint */
  const cache = useRef(new Map<string, string[]>())

  /** Solo manda la última lectura pedida: cambiar de día no espera a la otra */
  const pedidoRef = useRef(0)

  /** Las bases de la lectura en curso, para no tenerlas como dependencia */
  const basesRef = useRef(bases)
  basesRef.current = bases

  useEffect(() => {
    const pedido = ++pedidoRef.current
    const delPedido = basesRef.current

    if (delPedido.length === 0) {
      setOrigenes(new Map())
      setFallidas([])
      setError(null)
      setStatus('ready')

      return
    }

    setStatus('loading')
    setError(null)

    void (async () => {
      const cruce = new Map<string, OrigenSms>()
      const noLeidas: BaseFallida[] = []

      for (const base of delPedido) {
        let phones = cache.current.get(base.id)

        if (!phones) {
          try {
            phones = await readAllPhonesOf(await fetchFileBuffer(base.id))
            cache.current.set(base.id, phones)
          } catch (cause) {
            noLeidas.push({
              name: base.fileName ?? 'Base',
              motivo:
                cause instanceof Error ? cause.message : 'No se pudo leer.',
            })

            continue
          }
        }

        // Ya se pidió otro día: lo leído queda en la caché, pero no se pinta
        if (pedido !== pedidoRef.current) return

        sumarBase(cruce, base, phones)
      }

      if (pedido !== pedidoRef.current) return

      setOrigenes(cruce)
      setFallidas(noLeidas)

      // Todas fallaron: no hay cruce que mostrar, y decir «0 de la campaña»
      // sería mentir
      if (noLeidas.length === delPedido.length) {
        setError('No se pudo leer ninguna base de SMS.')
        setStatus('error')
      } else {
        setStatus('ready')
      }
    })()
  }, [clave, fetchFileBuffer])

  return { status, error, bases, fallidas, origenes }
}
