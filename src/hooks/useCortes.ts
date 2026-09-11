import { useCallback, useEffect, useMemo, useRef, useState } from 'react'

import {
  esAsesor,
  fetchArranque,
  fetchCampanas,
  fetchGestiones,
  fetchPlantilla,
  guardarFiltros,
  isoDate,
  leerFiltros,
  tipificacionesDe,
  usuariosNoAsesor,
} from '../services/cortes'
import type { Campana, Gestion, Tipificacion } from '../services/cortes'
import { leerDirectorio } from '../services/plantillaCortes'
import type { Directorio } from '../services/plantillaCortes'
import { useAutoRefresh } from './useAutoRefresh'

export type CortesStatus = 'loading' | 'ready' | 'error'

/** Un usuario de OCM que no es asesor, con cuántas gestiones trae */
export interface NoAsesor {
  agent: string
  gestiones: number
}

export interface CortesData {
  status: CortesStatus
  error: string | null

  /** Las campañas de OCM */
  campanas: Campana[]
  /** Las elegidas; el corte junta la gestión de todas */
  elegidas: string[]
  alternarCampana: (id: string) => void

  /** yyyy-mm-dd */
  desde: string
  hasta: string
  setDesde: (date: string) => void
  setHasta: (date: string) => void

  /** Todo lo que devolvió OCM, sin filtrar */
  gestiones: Gestion[]
  /** Lo que va al corte: sin los usuarios que no son asesores */
  filas: Gestion[]
  /** Los usuarios en minúscula que aparecieron, para elegirlos a mano */
  noAsesores: NoAsesor[]
  /** Los que se decidió dejar dentro pese a no ser asesores */
  incluidos: string[]
  alternarUsuario: (agent: string) => void

  /** Las tipificaciones que trae la gestión, con lo que pesa cada una */
  tipificaciones: Tipificacion[]
  /** Las que están fuera del corte */
  excluidas: string[]
  alternarTipificacion: (resultdesc: string) => void
  /** Deja fuera lo que puso el marcador: ReCall, Out of Time… */
  soloTipificaciones: () => void
  /** Vuelve a mostrarlas todas */
  todasLasTipificaciones: () => void

  /** La planilla que se va a llenar */
  plantilla: ArrayBuffer | null
  plantillaNombre: string | null
  plantillaError: string | null
  /** Las tablas que la planilla consulta: asesores, campañas y embudo */
  directorio: Directorio | null
  usarPlantilla: (file: File) => Promise<void>

  lastSync: Date | null
  refresh: (force?: boolean) => Promise<void>
}

/**
 * Las campañas con las que abre el módulo.
 *
 * Son las dos que la operación baja para el corte. Si en OCM se llamaran de
 * otra forma, no se marca ninguna y se eligen a mano: vale más eso que traer
 * la campaña equivocada.
 */
const CAMPANAS_DEL_CORTE = ['HOGAR', 'Recuperacion_hogar']

/** Cómo se llama la planilla que trae la aplicación */
const PLANTILLA_PROPIA = 'La planilla de la operación'

/**
 * La gestión de OCM para armar los cortes.
 *
 * Se lee por campaña y por rango de días porque así se trabaja: casi siempre es
 * el día de hoy, y de vez en cuando se rehace el corte de ayer. Cambiar
 * cualquiera de los tres vuelve a leer.
 */
export function useCortes(): CortesData {
  const hoy = useMemo(() => isoDate(new Date()), [])

  const [campanas, setCampanas] = useState<Campana[]>([])
  const [elegidas, setElegidas] = useState<string[]>([])
  const [desde, setDesde] = useState(hoy)
  const [hasta, setHasta] = useState(hoy)

  const [status, setStatus] = useState<CortesStatus>('loading')
  const [error, setError] = useState<string | null>(null)
  const [gestiones, setGestiones] = useState<Gestion[]>([])
  const [lastSync, setLastSync] = useState<Date | null>(null)

  /** Los usuarios que no son asesores y aun así se quieren en el corte */
  const [incluidos, setIncluidos] = useState<string[]>([])

  /**
   * Las tipificaciones que se dejaron fuera.
   *
   * Se guardan las excluidas y no las elegidas para que una tipificación nueva
   * —una que la operación empiece a usar a media mañana— entre sola en el
   * corte en vez de quedarse fuera sin que nadie se entere.
   */
  const [excluidas, setExcluidas] = useState<string[]>([])

  /**
   * Lo desmarcado se recuerda mientras la API no se reinicie.
   *
   * Salir del módulo lo desmonta y recargar la página lo vuelve a montar, y en
   * las dos cosas se perdía la selección: había que volver a destildar las
   * mismas tipificaciones cada vez. Se guarda en el navegador junto al arranque
   * de la API, así que aguanta las dos y se limpia sola cuando la API se
   * reinicia, que es lo que se pidió.
   *
   * Hasta saber el arranque no se guarda nada: escribir antes sería pisar lo
   * que hay con lo que aún no se ha leído.
   */
  const arranqueRef = useRef<string | null>(null)
  const [hidratado, setHidratado] = useState(false)

  /** Si lo guardado traía campañas, manda sobre las que se marcan por defecto */
  const campanasRestauradas = useRef(false)

  useEffect(() => {
    let vivo = true

    fetchArranque()
      .then((arranque) => {
        if (!vivo) return

        arranqueRef.current = arranque

        const guardado = leerFiltros(arranque)

        if (guardado) {
          // Se marca aunque venga vacío: dejar todas las campañas sin marcar
          // también es una decisión, y volver a marcarlas sería pisarla
          campanasRestauradas.current = true

          setElegidas(guardado.elegidas)
          setExcluidas(guardado.excluidas)
          setIncluidos(guardado.incluidos)
        }
      })
      // Sin /api/health no se recuerda nada, que es como estaba antes
      .catch(() => {})
      .finally(() => {
        if (vivo) setHidratado(true)
      })

    return () => {
      vivo = false
    }
  }, [])

  useEffect(() => {
    if (!hidratado) return

    guardarFiltros(arranqueRef.current, { elegidas, excluidas, incluidos })
  }, [hidratado, elegidas, excluidas, incluidos])

  const [plantilla, setPlantilla] = useState<ArrayBuffer | null>(null)
  const [plantillaNombre, setPlantillaNombre] = useState<string | null>(null)
  const [plantillaError, setPlantillaError] = useState<string | null>(null)
  const [directorio, setDirectorio] = useState<Directorio | null>(null)

  /**
   * Número de la lectura en curso.
   *
   * Cambiar de día o de campaña mientras la anterior va en camino es normal, y
   * la que llegue tarde no puede pisar a la última que se pidió. También cubre
   * el doble montaje de StrictMode.
   */
  const pedidoRef = useRef(0)

  // Se leen por referencia para que `load` no cambie en cada tecleo de fecha
  const queryRef = useRef({ elegidas, desde, hasta })
  queryRef.current = { elegidas, desde, hasta }

  /** Las campañas se leen una vez: no cambian durante el día */
  useEffect(() => {
    let vivo = true

    fetchCampanas()
      .then((data) => {
        if (!vivo) return

        setCampanas(data.campaigns)
        setElegidas((previous) =>
          previous.length || campanasRestauradas.current
            ? previous
            : data.campaigns
                .filter((campana) => CAMPANAS_DEL_CORTE.includes(campana.name))
                .map((campana) => campana.id),
        )
      })
      .catch((cause: unknown) => {
        if (!vivo) return

        setError(
          cause instanceof Error
            ? cause.message
            : 'No se pudieron leer las campañas de OCM.',
        )
        setStatus('error')
      })

    return () => {
      vivo = false
    }
  }, [])

  /** La planilla propia, que es con la que se trabaja salvo que se elija otra */
  const cargarPlantilla = useCallback(
    async (nombre: string, leer: () => Promise<ArrayBuffer>) => {
      setPlantillaError(null)

      try {
        const buffer = await leer()

        setPlantilla(buffer)
        setPlantillaNombre(nombre)
        // De aquí salen el nombre del asesor y el embudo, que es lo que hace
        // que la pantalla muestre las mismas tablas que va a tener el Excel
        setDirectorio(await leerDirectorio(buffer))
      } catch (cause) {
        setPlantilla(null)
        setPlantillaNombre(null)
        setDirectorio(null)
        setPlantillaError(
          cause instanceof Error
            ? cause.message
            : 'No se pudo leer la planilla.',
        )
      }
    },
    [],
  )

  useEffect(() => {
    void cargarPlantilla(PLANTILLA_PROPIA, fetchPlantilla)
  }, [cargarPlantilla])

  const usarPlantilla = useCallback(
    async (file: File) => {
      await cargarPlantilla(file.name, () => file.arrayBuffer())
    },
    [cargarPlantilla],
  )

  const load = useCallback(async (force = false, defondo = false) => {
    const { elegidas: ids, desde: from, hasta: to } = queryRef.current

    if (ids.length === 0) {
      setGestiones([])
      setStatus('ready')

      return
    }

    const pedido = ++pedidoRef.current

    /**
     * La lectura de fondo no anuncia que está leyendo: pasa cada pocos
     * segundos y sería un parpadeo constante sobre datos que ya están. Cambiar
     * de campaña o de fecha sí lo anuncia, porque lo que se ve dejó de valer.
     */
    setStatus((previous) => (defondo && previous === 'ready' ? 'ready' : 'loading'))
    setError(null)

    try {
      // Las campañas van a la vez: son consultas distintas de OCM y el corte
      // las junta, así que esperar una detrás de otra sería el doble de espera
      const respuestas = await Promise.all(
        ids.map((id) => fetchGestiones(id, from, to, force)),
      )

      if (pedido !== pedidoRef.current) return

      setGestiones(respuestas.flatMap((respuesta) => respuesta.rows))
      setLastSync(new Date())
      setStatus('ready')
    } catch (cause) {
      if (pedido !== pedidoRef.current) return

      setGestiones([])
      setError(
        cause instanceof Error
          ? cause.message
          : 'No se pudo leer la gestión de OCM.',
      )
      setStatus('error')
    }
  }, [])

  // Se espera a saber qué había guardado: leer antes sería pedirle a OCM la
  // gestión de unas campañas que quizá no son las que quedaron marcadas
  useEffect(() => {
    if (!hidratado) return

    void load()
  }, [load, hidratado, elegidas, desde, hasta])

  /**
   * El corte del día se mantiene solo: el módulo queda abierto mientras la
   * operación gestiona, y lo que entra tiene que verse sin recargar. Un corte
   * de días pasados ya no cambia, así que no se sondea.
   */
  useAutoRefresh(
    useCallback(() => {
      void load(false, true)
    }, [load]),
    { enabled: hasta >= hoy },
  )

  const alternarCampana = useCallback((id: string) => {
    setElegidas((previous) =>
      previous.includes(id)
        ? previous.filter((otra) => otra !== id)
        : [...previous, id],
    )
  }, [])

  const alternarUsuario = useCallback((agent: string) => {
    setIncluidos((previous) =>
      previous.includes(agent)
        ? previous.filter((otro) => otro !== agent)
        : [...previous, agent],
    )
  }, [])

  const noAsesores = useMemo(() => usuariosNoAsesor(gestiones), [gestiones])

  /** La gestión que queda tras apartar a los que no son asesores */
  const deAsesores = useMemo(
    () =>
      gestiones.filter(
        (gestion) => esAsesor(gestion.agent) || incluidos.includes(gestion.agent),
      ),
    [gestiones, incluidos],
  )

  // Las tipificaciones se cuentan sobre eso y no sobre todo lo que vino: si un
  // usuario está fuera del corte, lo suyo tampoco tiene que pesar en la lista
  const tipificaciones = useMemo(
    () => tipificacionesDe(deAsesores),
    [deAsesores],
  )

  const alternarTipificacion = useCallback((resultdesc: string) => {
    setExcluidas((previous) =>
      previous.includes(resultdesc)
        ? previous.filter((otra) => otra !== resultdesc)
        : [...previous, resultdesc],
    )
  }, [])

  const tipificacionesRef = useRef(tipificaciones)
  tipificacionesRef.current = tipificaciones

  const soloTipificaciones = useCallback(() => {
    setExcluidas(
      tipificacionesRef.current
        .filter((tipificacion) => tipificacion.estadoMarcador)
        .map((tipificacion) => tipificacion.resultdesc),
    )
  }, [])

  const todasLasTipificaciones = useCallback(() => setExcluidas([]), [])

  /**
   * Lo que va al corte.
   *
   * Fuera quedan los usuarios que no son asesores —los que OCM devuelve en
   * minúsculas—, que es lo que antes se borraba a mano del CSV. Cualquiera de
   * ellos se puede volver a meter marcándolo en la lista.
   */
  const filas = useMemo(
    () =>
      deAsesores.filter(
        (gestion) => !excluidas.includes(gestion.resultdesc),
      ),
    [deAsesores, excluidas],
  )

  return {
    status,
    error,
    campanas,
    elegidas,
    alternarCampana,
    desde,
    hasta,
    setDesde,
    setHasta,
    gestiones,
    filas,
    noAsesores,
    incluidos,
    alternarUsuario,
    tipificaciones,
    excluidas,
    alternarTipificacion,
    soloTipificaciones,
    todasLasTipificaciones,
    plantilla,
    plantillaNombre,
    plantillaError,
    directorio,
    usarPlantilla,
    lastSync,
    refresh: load,
  }
}
