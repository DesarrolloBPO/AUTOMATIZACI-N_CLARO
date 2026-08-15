import { useCallback, useEffect, useRef, useState } from 'react'

import {
  fetchBulkSendDetail,
  fetchBulkSends,
  matchBulkSends,
} from '../services/realbot'
import type { SendRecord } from '../data/sends'
import type { Tracking } from './useTracking'

/**
 * Tope de archivos que se leen por corrida, para no bajar medio SharePoint.
 *
 * Da para varios días completos de lotes: el 13/08 fueron 10. Lo que se baja
 * queda en memoria, así que una segunda corrida sobre los mismos archivos no
 * vuelve a pedirlos.
 */
const MAX_POR_CORRIDA = 40

export interface RealbotSync {
  running: boolean
  /** Cuántos envíos pasaron solos a LISTO en la última corrida */
  matched: number
  /** Archivos que tenían varios candidatos y quedaron para elegir a mano */
  ambiguous: number
  error: string | null
  clear: () => void
  run: () => Promise<void>
}

interface Options {
  sends: SendRecord[]
  tracking: Tracking
  countRowsOf: (send: SendRecord) => Promise<number | null>
  /** Sin conexión con SharePoint no hay archivos reales que cruzar */
  enabled: boolean
  /** Cambia cuando llegan datos nuevos de SharePoint: dispara una corrida */
  syncKey: string | null
}

/**
 * Pasa a LISTO, sin que nadie marque nada, los envíos de WhatsApp que RealBot
 * ya reporta como enviados.
 *
 * Por cada archivo sin cruzar de un día en el que hubo envíos masivos se leen
 * sus filas y se busca su envío en RealBot: primero por número de lote, y si
 * el día no cuadra, por cantidad. Si sale uno solo se marca con la hora del
 * último mensaje y con la cantidad que salió bien. Si hay varios se deja para
 * que el usuario elija: preferimos no marcar a marcar mal.
 *
 * También entran los que ya están en LISTO pero sin `jobId`, que son los que
 * se marcaron a mano y quedaron con las filas del archivo en vez de con los
 * mensajes que de verdad salieron.
 */
export function useRealbotSync({
  sends,
  tracking,
  countRowsOf,
  enabled,
  syncKey,
}: Options): RealbotSync {
  const [running, setRunning] = useState(false)
  const [matched, setMatched] = useState(0)
  const [ambiguous, setAmbiguous] = useState(0)
  const [error, setError] = useState<string | null>(null)

  /** Archivos ya revisados: no se vuelven a bajar en cada render */
  const seen = useRef(new Set<string>())
  const runningRef = useRef(false)

  /**
   * Los envíos y el seguimiento se leen por referencia dentro de la corrida:
   * así el efecto no se vuelve a disparar cada vez que se marca uno.
   */
  const sendsRef = useRef(sends)
  const trackingRef = useRef(tracking)

  sendsRef.current = sends
  trackingRef.current = tracking

  const run = useCallback(async () => {
    if (!enabled || runningRef.current) return

    const pendientes = sendsRef.current.filter((send) => {
      if (send.channel !== 'WhatsApp' || seen.current.has(send.id)) return false

      if (!send.done) return true

      const fuente = trackingRef.current.entries[send.id]?.timeSource

      // Sin `timeSource` el marcado viene de una versión anterior y se quedó
      // con las filas del archivo (129) en vez de con los mensajes que de
      // verdad salieron (128). Con `created` quedó en la hora de arranque, y
      // puede que ahora sí se pueda reconstruir la del último mensaje. En los
      // dos casos se vuelve a cruzar aunque ya tenga jobId
      return !fuente || fuente === 'created'
    })

    if (pendientes.length === 0) return

    runningRef.current = true
    setRunning(true)
    setError(null)

    try {
      const jobs = await fetchBulkSends()

      // Solo los días que ya tienen algún envío terminado: uno a medias no da
      // ni la hora del último mensaje ni la cantidad definitiva
      const dias = new Set(
        jobs.filter((job) => job.finished).map((job) => job.date),
      )

      /** Días con algún envío todavía en curso: hay que volver a mirarlos */
      const enCurso = new Set(
        jobs.filter((job) => !job.finished).map((job) => job.date),
      )

      // Lotes de WhatsApp por día: sin ese número no se puede cruzar por lote
      const lotesPorDia = new Map<string, number>()

      for (const send of sendsRef.current) {
        if (send.channel !== 'WhatsApp' || !send.batch) continue

        lotesPorDia.set(send.date, (lotesPorDia.get(send.date) ?? 0) + 1)
      }

      const objetivos = pendientes
        .filter((send) => dias.has(send.date))
        .slice(0, MAX_POR_CORRIDA)

      const enRevision = new Set(objetivos.map((send) => send.id))

      /**
       * Envíos ya asignados a otro archivo: ninguno puede quedar en dos.
       *
       * Los de esta corrida quedan fuera a propósito. Un archivo que se está
       * volviendo a cruzar tiene su envío apuntado de antes, y si contara como
       * usado se bloquearía a sí mismo: el cruce por lote lo descartaría y el
       * marcado viejo se quedaría como está.
       */
      const usados = new Set(
        Object.entries(trackingRef.current.entries)
          .filter(([id]) => !enRevision.has(id))
          .map(([, entry]) => entry.jobId)
          .filter((id): id is string => Boolean(id)),
      )

      let listos = 0
      let dudosos = 0

      for (const send of objetivos) {
        // Con un envío del día a medias no se toca nada: el orden de los lotes
        // todavía no está cerrado y cruzar por cantidad marcaría el que no es.
        // Tampoco se da por revisado, para reintentarlo cuando el día termine
        if (enCurso.has(send.date)) continue

        seen.current.add(send.id)

        const filas = send.fileName
          ? await countRowsOf(send)
          : (send.quantity ?? null)

        const candidatos = matchBulkSends(
          send,
          filas,
          jobs,
          usados,
          lotesPorDia.get(send.date) ?? null,
        )

        if (candidatos.length !== 1) {
          if (candidatos.length > 1) dudosos += 1
          continue
        }

        const [job] = candidatos

        usados.add(job.jobId)

        // Del detalle salen los números que fallaron y, con la fecha, la hora
        // del último mensaje del envío
        const detalle = await fetchBulkSendDetail(job.jobId, job.date).catch(
          () => null,
        )

        // La cantidad es la que salió bien, no la del archivo: si de 129 uno
        // falló, al seguimiento van 128
        trackingRef.current.markDone(
          send.id,
          detalle?.successCount ?? job.successCount,
          {
            // La hora del último mensaje del envío, no la de arranque
            sentAt: detalle?.sentAt ?? job.sentAt,
            timeSource: detalle?.timeSource ?? job.timeSource,
            jobId: job.jobId,
            errorCount: detalle?.errorCount ?? job.errorCount,
            errorRows: detalle?.errorRows ?? [],
          },
        )

        listos += 1
      }

      setMatched(listos)
      setAmbiguous(dudosos)
    } catch (cause) {
      setError(
        cause instanceof Error ? cause.message : 'No se pudo consultar RealBot.',
      )
    } finally {
      runningRef.current = false
      setRunning(false)
    }
  }, [countRowsOf, enabled])

  /** Una corrida por cada lectura de SharePoint, no por cada render */
  const lastKey = useRef<string | null>(null)

  useEffect(() => {
    if (!enabled || !syncKey || lastKey.current === syncKey) return

    lastKey.current = syncKey

    void run()
  }, [enabled, syncKey, run])

  const clear = useCallback(() => {
    setMatched(0)
    setAmbiguous(0)
    setError(null)
  }, [])

  return { running, matched, ambiguous, error, clear, run }
}
