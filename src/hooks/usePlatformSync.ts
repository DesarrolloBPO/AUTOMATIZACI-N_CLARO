import { useCallback, useEffect, useRef, useState } from 'react'

import { PlatformNotConfiguredError } from '../services/platformError'
import {
  fitsByQuantity,
  isDetailComplete,
  matchBulkSends,
  MIN_PHONE_MATCH,
  missingRecipients,
  phoneMatch,
  resolveBulkSend,
} from '../services/realbot'
import type { BulkSend, BulkSendDetail } from '../services/realbot'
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

/**
 * Cuántos marcados se comprueban por corrida.
 *
 * Comprobar cuesta leer el archivo y, cuando hay dos envíos del mismo tamaño
 * ese día, pedir los destinatarios del envío. Se hace una sola vez por archivo
 * y por sesión, empezando por los más recientes, que son los que importan.
 */
const MAX_COMPROBACIONES = 10

export interface PlatformSync {
  running: boolean
  /** Cuántos envíos pasaron solos a LISTO en la última corrida */
  matched: number
  /** Archivos que tenían varios candidatos y quedaron para elegir a mano */
  ambiguous: number
  error: string | null
  clear: () => void
  run: () => Promise<void>
  /**
   * Olvida lo ya revisado, para que la siguiente corrida vuelva a cruzar
   * **todo** el canal. Es lo que hace el botón «Actualizar».
   */
  reset: () => void
}

/**
 * La plataforma por la que sale un canal.
 *
 * Hay dos: RealBot manda los WhatsApp e Inalambria los SMS. Las dos devuelven
 * envíos con la misma forma, así que lo único que cambia entre ellas es de
 * dónde se piden y si publican el detalle de los que fallaron.
 */
export interface Platform {
  /** Canal de los archivos que le tocan a esta plataforma */
  channel: SendRecord['channel']
  /** Cómo se llama en los mensajes de error */
  label: string
  fetchSends: (date?: string) => Promise<BulkSend[]>
  /**
   * Detalle de un envío: los destinatarios que no salieron y, en RealBot, la
   * hora del último mensaje. Inalambria no lo publica, así que va sin esto.
   */
  fetchDetail?: (jobId: string, date?: string) => Promise<BulkSendDetail>
  /**
   * A qué números salió un envío. Con esto se sabe **qué archivo** fue cuando
   * la cantidad no alcanza para distinguirlo. RealBot no los publica; el panel
   * de Inalambria sí.
   */
  fetchPhones?: (jobId: string) => Promise<string[]>
}

interface Options {
  platform: Platform
  sends: SendRecord[]
  tracking: Tracking
  countRowsOf: (send: SendRecord) => Promise<number | null>
  /** Los celulares del archivo, para desempatar cuando hay varios candidatos */
  phonesOf: (send: SendRecord) => Promise<string[] | null>
  /** Sin conexión con SharePoint no hay archivos reales que cruzar */
  enabled: boolean
  /** Cambia cuando llegan datos nuevos de SharePoint: dispara una corrida */
  syncKey: string | null
}

/**
 * Pasa a LISTO, sin que nadie marque nada, los envíos que la plataforma ya
 * reporta como enviados.
 *
 * Por cada archivo sin cruzar de un día en el que hubo envíos masivos se leen
 * sus filas y se busca su envío: primero por número de lote, y si el día no
 * cuadra, por cantidad.
 *
 * Solo se marca cuando el envío queda confirmado —la cantidad cuadra exacta, o
 * los celulares del archivo son los del envío—, con la hora que reporta la
 * plataforma y con la cantidad que salió bien. Lo demás se deja sin marcar
 * para que el usuario elija: preferimos no marcar a marcar mal.
 *
 * También entran los que ya están en LISTO pero sin `jobId`, que son los que
 * se marcaron a mano y quedaron con las filas del archivo en vez de con los
 * mensajes que de verdad salieron.
 */
export function usePlatformSync({
  platform,
  sends,
  tracking,
  countRowsOf,
  phonesOf,
  enabled,
  syncKey,
}: Options): PlatformSync {
  const [running, setRunning] = useState(false)
  const [matched, setMatched] = useState(0)
  const [ambiguous, setAmbiguous] = useState(0)
  const [error, setError] = useState<string | null>(null)

  /** Archivos ya revisados: no se vuelven a bajar en cada render */
  const seen = useRef(new Set<string>())

  /** Marcados ya comprobados contra su envío: se hace una vez por sesión */
  const comprobados = useRef(new Set<string>())
  const runningRef = useRef(false)

  /**
   * Los envíos y el seguimiento se leen por referencia dentro de la corrida:
   * así el efecto no se vuelve a disparar cada vez que se marca uno.
   */
  const sendsRef = useRef(sends)
  const trackingRef = useRef(tracking)
  const platformRef = useRef(platform)

  sendsRef.current = sends
  trackingRef.current = tracking
  platformRef.current = platform

  const run = useCallback(async () => {
    if (!enabled || runningRef.current) return

    const { channel, label, fetchSends, fetchDetail, fetchPhones } =
      platformRef.current

    const delCanal = sendsRef.current.filter((send) => send.channel === channel)

    const sinCruzar = delCanal.filter((send) => {
      if (seen.current.has(send.id)) return false

      if (!send.done) return true

      const fuente = trackingRef.current.entries[send.id]?.timeSource

      // Sin `timeSource` el marcado viene de una versión anterior y se quedó
      // con las filas del archivo (129) en vez de con los mensajes que de
      // verdad salieron (128). Con `created` quedó en la hora de arranque, y
      // puede que ahora sí se pueda reconstruir la del último mensaje. En los
      // dos casos se vuelve a cruzar aunque ya tenga jobId
      return !fuente || fuente === 'created'
    })

    /** Ya marcados con un envío, que todavía nadie comprobó que sea el suyo */
    const porComprobar = delCanal.filter((send) => {
      if (comprobados.current.has(send.id) || !send.fileName) return false

      const entry = trackingRef.current.entries[send.id]

      return Boolean(entry?.done && entry.jobId)
    })

    if (sinCruzar.length === 0 && porComprobar.length === 0) return

    runningRef.current = true
    setRunning(true)
    setError(null)

    try {
      const jobs = await fetchSends()

      // Solo los días que ya tienen algún envío terminado: uno a medias no da
      // ni la hora del último mensaje ni la cantidad definitiva
      const dias = new Set(
        jobs.filter((job) => job.finished).map((job) => job.date),
      )

      /** Días con algún envío todavía en curso: hay que volver a mirarlos */
      const enCurso = new Set(
        jobs.filter((job) => !job.finished).map((job) => job.date),
      )

      /**
       * Suelta los marcados que no pueden ser de su envío.
       *
       * Un archivo de 250 filas marcado con un envío de 741 destinatarios está
       * mal marcado, y además hace daño doble: el archivo que sí era ese envío
       * no lo encuentra libre y se queda sin marcar. Es lo que pasó el 18/08
       * con los SMS —tres marcados, uno de ellos con la base del otro grupo—.
       *
       * Se sueltan aquí, antes de repartir, para que en esta misma corrida
       * vuelvan a cruzarse contra todos los envíos del día.
       */
      const porJob = new Map(jobs.map((job) => [job.jobId, job]))

      /** Los que se soltaron: el seguimiento todavía no refleja el cambio */
      const liberados = new Set<string>()

      const soltar = (id: string) => {
        trackingRef.current.unmarkDone(id)
        liberados.add(id)
        seen.current.delete(id)
      }

      for (const send of porComprobar.slice(0, MAX_COMPROBACIONES)) {
        const jobId = trackingRef.current.entries[send.id]?.jobId
        const job = jobId ? porJob.get(jobId) : null

        // Un envío fuera de la ventana consultada no se puede juzgar
        if (!job) continue

        comprobados.current.add(send.id)

        const filas = await countRowsOf(send)

        if (filas === null) continue

        if (!fitsByQuantity(filas, job.total)) {
          soltar(send.id)
          continue
        }

        /**
         * Dos envíos del día que le cuadran por cantidad: entonces la cantidad
         * no prueba nada y el marcado pudo quedar cambiado entre los dos —la
         * hora de uno en el archivo del otro—. Se comprueba por números, que es
         * lo único que distingue dos bases de 250 del mismo día.
         */
        const gemelos = jobs.filter(
          (item) => item.date === send.date && fitsByQuantity(filas, item.total),
        )

        if (gemelos.length < 2 || !fetchPhones) continue

        const celulares = (await phonesOf(send).catch(() => null)) ?? []
        const suyos = await fetchPhones(job.jobId).catch(() => null)

        // Sin números de alguno de los dos lados no hay nada que comprobar: se
        // deja como está, que es lo que alguien decidió antes
        if (celulares.length === 0 || !suyos || suyos.length === 0) continue

        if (phoneMatch(celulares, suyos) < MIN_PHONE_MATCH) soltar(send.id)
      }

      const sinCruzarIds = new Set(sinCruzar.map((send) => send.id))

      const pendientes = delCanal.filter(
        (send) => sinCruzarIds.has(send.id) || liberados.has(send.id),
      )

      // Lotes del canal por día: sin ese número no se puede cruzar por lote
      const lotesPorDia = new Map<string, number>()

      for (const send of sendsRef.current) {
        if (send.channel !== channel || !send.batch) continue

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
          .filter(([id]) => !enRevision.has(id) && !liberados.has(id))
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

        // Los celulares del archivo, que son la única prueba firme de qué
        // envío fue: se leen siempre que la plataforma publique los suyos, no
        // solo cuando hay varios candidatos. Un candidato único tampoco es
        // garantía de nada cuando la cantidad no cuadra
        const celulares =
          fetchPhones && send.fileName
            ? ((await phonesOf(send).catch(() => null)) ?? [])
            : []

        const job = await resolveBulkSend({
          candidates: candidatos,
          quantity: filas,
          phones: celulares,
          fetchPhones,
        })

        if (!job) {
          // Con los números en la mano el descarte es firme: ninguno de los
          // envíos del día salió a los celulares de este archivo, así que no
          // hay nada que preguntarle a nadie. Sin ellos sí queda la duda
          if (celulares.length === 0 && candidatos.length > 0) dudosos += 1

          continue
        }

        usados.add(job.jobId)

        // Del detalle salen los números que fallaron y, con la fecha, la hora
        // del último mensaje del envío. Inalambria no lo publica
        const respuesta = fetchDetail
          ? await fetchDetail(job.jobId, job.date).catch(() => null)
          : null

        // Un detalle corto no sirve para nada de esto: manda el resumen
        const detalle = isDetailComplete(job, respuesta) ? respuesta : null

        // Los del archivo que no llegaron a tener mensaje. La plataforma no los
        // cuenta como fallidos —para ella no existen—, así que se suman a los
        // que sí reportó: para la operación las dos cosas son lo mismo, un
        // número al que hay que volver
        const sinMensaje = missingRecipients(celulares, detalle?.phones)

        const fallidos = [...(detalle?.errorRows ?? []), ...sinMensaje]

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
            errorCount:
              (detalle?.errorCount ?? job.errorCount) + sinMensaje.length,
            errorRows: fallidos,
          },
        )

        listos += 1
      }

      setMatched(listos)
      setAmbiguous(dudosos)
    } catch (cause) {
      // Sin credenciales de la plataforma no hay nada que sincronizar, y no es
      // una falla: el canal se sigue marcando a mano. No se avisa nada, que es
      // como estaba antes de conectar la plataforma. En cuanto se ponga la
      // credencial (p. ej. el token de Inalambria), esto empieza a correr solo.
      if (cause instanceof PlatformNotConfiguredError) return

      setError(
        cause instanceof Error
          ? cause.message
          : `No se pudo consultar ${label}.`,
      )
    } finally {
      runningRef.current = false
      setRunning(false)
    }
  }, [countRowsOf, phonesOf, enabled])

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

  /**
   * Borra la memoria de la sesión: los archivos ya revisados y los marcados ya
   * comprobados. Además suelta `lastKey`, para que la lectura de SharePoint
   * que viene detrás dispare una corrida aunque su hora ya se hubiera visto.
   */
  const reset = useCallback(() => {
    seen.current.clear()
    comprobados.current.clear()
    lastKey.current = null

    setMatched(0)
    setAmbiguous(0)
    setError(null)
  }, [])

  return { running, matched, ambiguous, error, clear, run, reset }
}
