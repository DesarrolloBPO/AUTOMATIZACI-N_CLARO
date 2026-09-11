import { useCallback, useMemo, useState, useEffect } from 'react'

import Sidebar from './components/Sidebar'
import type { Page } from './components/Sidebar'
import Header from './components/Header'
import Novedades from './components/Novedades'
import RpaExcel from './components/RpaExcel'
import Tipificaciones from './components/Tipificaciones'
import Cortes from './components/Cortes'
import Wasapi from './components/Wasapi'
import SendFilters from './components/SendFilters'
import { emptyFilters } from './data/filters'
import type { FilterState } from './data/filters'
import SendTable from './components/SendTable'
import SentTotals from './components/SentTotals'
import SharePointFolders from './components/SharePointFolders'
import BatchDialog from './components/BatchDialog'
import RealbotPicker from './components/RealbotPicker'
import TrackingExport from './components/TrackingExport'
import TrackingPanel from './components/TrackingPanel'
import { defaultTrackingColumns } from './services/trackingExport'
import type { TrackingColumnKey } from './services/trackingExport'
import {
  isDetailComplete,
  matchBulkSends,
  missingRecipients,
  RealbotOutdatedError,
  resolveBulkSend,
  unfinishedThatDay,
} from './services/realbot'
import type { BulkSend } from './services/realbot'
import { totalEnviado } from './services/enviados'
import { PlatformNotConfiguredError } from './services/platformError'
import { INALAMBRIA, platformFor, REALBOT } from './services/platforms'

import { sharePointFolders } from './data/sharepointFolders'
import { useSharePoint } from './hooks/useSharePoint'
import { useActivosOt } from './hooks/useActivosOt'
import { useBasePlana } from './hooks/useBasePlana'
import { useFolderWatch } from './hooks/useFolderWatch'
import { useSharePointEvents } from './hooks/useSharePointEvents'
import type { CambioEmpujado } from './services/graph'
import type { WatchedFolder } from './hooks/useFolderWatch'
import { useTracking } from './hooks/useTracking'
import { usePlatformSync } from './hooks/usePlatformSync'
import { useAutoRefresh } from './hooks/useAutoRefresh'
import { useFileActions } from './hooks/useFileActions'
import type { ExportFormat } from './hooks/useFileActions'
import { sends as mockSends } from './data/sends'
import type { SendRecord } from './data/sends'

/** Ruedita de carga para el botón «Actualizar», sin librería de iconos */
function SpinnerIcon({ className = '' }: { className?: string }) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.5"
      strokeLinecap="round"
      className={`animate-spin ${className}`}
      aria-hidden="true"
    >
      {/* El aro completo, apagado, y encima el trozo que gira */}
      <circle cx="12" cy="12" r="9" className="opacity-25" />
      <path d="M21 12a9 9 0 0 0-9-9" />
    </svg>
  )
}

/** Hora local en formato HH:mm:ss a partir de una fecha ISO */
function timeOf(iso: string) {
  const date = new Date(iso)
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
}

function App() {
  /** Pantalla que se está viendo, la que elige el menú lateral */
  const [page, setPage] = useState<Page>('novedades')

  const [filters, setFilters] = useState<FilterState>(emptyFilters)

  const updateFilters = (changes: Partial<FilterState>) => {
    setFilters((previous) => ({ ...previous, ...changes }))
  }

  // Conexión con SharePoint por Microsoft Graph
  const sharePoint = useSharePoint()
  const tracking = useTracking()

  /**
   * Las columnas del seguimiento.
   *
   * Viven aquí y no dentro del botón de descarga porque el panel muestra esa
   * misma hoja: lo que se marca en el selector es lo que se ve en pantalla y
   * lo que trae el Excel.
   */
  const [trackingSelection, setTrackingSelection] = useState<
    TrackingColumnKey[]
  >(defaultTrackingColumns)

  /**
   * La carpeta de bases planas, que va por su lado.
   *
   * Se monta aquí —y no solo dentro de RPA Excel— porque Novedades también la
   * vigila: si solo viviera en esa pantalla, lo que entrara a Base Plana no se
   * vería hasta abrirla. La caché de la API absorbe el sondeo de más.
   */
  const basePlana = useBasePlana()

  /**
   * El consolidado de «Activos OT», la otra carpeta de la que salen bases.
   *
   * Va junto a la de bases planas y por las mismas razones: Novedades también
   * la vigila, así que no puede vivir solo dentro de RPA Excel.
   */
  const activosOt = useActivosOt()

  /**
   * Las carpetas que se vigilan, con lo que trajo la última lectura.
   *
   * `files: null` es «todavía no se ha leído», que no es lo mismo que una
   * carpeta vacía: useFolderWatch deja quietas las que llegan así, para no
   * tomar una lectura a medias como si todo hubiera desaparecido.
   */
  const watchedFolders = useMemo<WatchedFolder[]>(() => {
    const canales = sharePointFolders.map((folder) => ({
      id: folder.id,
      name: folder.name,
      url: folder.url,
      channel: folder.channel,
      group: folder.group,
      files: sharePoint.filesByFolder[folder.id] ?? null,
      error: sharePoint.folderErrors[folder.id] ?? null,
    }))

    return [
      ...canales,
      {
        id: 'BASE-PLANA',
        name: 'Base Plana',
        url: basePlana.url ?? '',
        channel: null,
        group: null,
        files: basePlana.status === 'ready' ? basePlana.files : null,
        error: basePlana.error,
      },
      {
        id: 'ACTIVOS-OT',
        name: 'Activos OT',
        url: activosOt.url ?? '',
        channel: null,
        group: null,
        files: activosOt.status === 'ready' ? activosOt.files : null,
        error: activosOt.error,
      },
    ]
  }, [
    sharePoint.filesByFolder,
    sharePoint.folderErrors,
    basePlana.files,
    basePlana.status,
    basePlana.error,
    basePlana.url,
    activosOt.files,
    activosOt.status,
    activosOt.error,
    activosOt.url,
  ])

  /** Los archivos que fueron entrando, que es de lo que vive Novedades */
  const watch = useFolderWatch(watchedFolders)

  /** Tras subir lotes se relee SharePoint sin caché, para que aparezcan ya */
  const refreshFolders = useCallback(() => {
    void sharePoint.refresh(true)
  }, [sharePoint])

  const fileActions = useFileActions(
    sharePoint.fetchFileBuffer,
    sharePoint.uploadSibling,
    refreshFolders,
  )

  /** Archivo para el que se está eligiendo la división en lotes */
  const [batchTarget, setBatchTarget] = useState<SendRecord | null>(null)

  /** Archivo para el que hay que elegir a cuál envío de la plataforma va */
  const [realbotTarget, setRealbotTarget] = useState<{
    send: SendRecord
    quantity: number | null
    candidates: BulkSend[]
  } | null>(null)

  /** La plataforma no respondió o el envío va a medias: se avisa una vez */
  const [realbotError, setRealbotError] = useState<string | null>(null)

  /** Con la API respondiendo se usan los archivos reales de SharePoint */
  const isLive = sharePoint.status === 'ready' && sharePoint.sends.length > 0

  /** Si la API está caída o las carpetas vacías, quedan los datos de ejemplo */
  const sourceSends = isLive ? sharePoint.sends : mockSends

  // Modo oscuro / claro
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    const savedTheme = localStorage.getItem('theme')
    return savedTheme ? savedTheme === 'dark' : true
  })

  // Aplicar tema
  useEffect(() => {
    const root = document.documentElement

    if (darkMode) {
      root.classList.add('dark')
      localStorage.setItem('theme', 'dark')
    } else {
      root.classList.remove('dark')
      localStorage.setItem('theme', 'light')
    }
  }, [darkMode])

  // Cambiar tema
  const toggleDarkMode = () => {
    setDarkMode((prev) => !prev)
  }

  /**
   * Cruza los archivos con el seguimiento guardado en el navegador.
   *
   * La hora sale, en este orden: la que reporta la plataforma que envió la
   * base (RealBot), la del marcado como listo, o la del archivo. La primera es
   * la buena; las otras dos son aproximaciones.
   */
  const allSends = useMemo(() => {
    return sourceSends.map((send) => {
      const entry = tracking.entries[send.id]

      if (!entry) return send

      const stamp = entry.sentAt ?? (entry.done ? entry.doneAt : null)

      return {
        ...send,
        campaign: entry.campaign ?? send.campaign ?? null,
        quantity: entry.quantity ?? send.quantity,
        errorCount: entry.errorCount,
        errorRows: entry.errorRows,
        done: entry.done,
        doneAt: entry.doneAt,
        sentAt: entry.sentAt,
        timeSource: entry.timeSource,
        time: stamp ? timeOf(stamp) : send.time,
      }
    })
  }, [sourceSends, tracking.entries])

  // Obtener grupos
  const groups = useMemo(() => {
    return [...new Set(allSends.map((send) => send.group))]
  }, [allSends])

  // Filtrar envíos
  const filteredSends = useMemo(() => {
    return allSends.filter((send) => {
      // Las fechas son yyyy-mm-dd, así que se comparan como texto
      const matchesDate =
        (!filters.dateFrom || send.date >= filters.dateFrom) &&
        (!filters.dateTo || send.date <= filters.dateTo)

      // Sin canales elegidos entran todos
      const matchesChannel =
        filters.channels.length === 0 ||
        filters.channels.includes(send.channel)

      const matchesGroup =
        filters.group === 'Todos' || send.group === filters.group

      return matchesDate && matchesChannel && matchesGroup
    })
  }, [allSends, filters])

  /**
   * Cada vez que se leen las carpetas, los envíos que la plataforma ya reporta
   * pasan solos a LISTO, con su hora real: los de WhatsApp contra RealBot y
   * los de SMS contra Inalambria.
   */
  const syncOptions = {
    sends: allSends,
    tracking,
    countRowsOf: fileActions.countRowsOf,
    phonesOf: fileActions.phonesOf,
    enabled: isLive,
    syncKey: sharePoint.lastSync?.toISOString() ?? null,
  }

  const whatsappSync = usePlatformSync({ platform: REALBOT, ...syncOptions })
  const smsSync = usePlatformSync({ platform: INALAMBRIA, ...syncOptions })

  /** Las dos corridas se muestran como una sola en el panel */
  const realbotSync = {
    running: whatsappSync.running || smsSync.running,
    matched: whatsappSync.matched + smsSync.matched,
    ambiguous: whatsappSync.ambiguous + smsSync.ambiguous,
    clear: () => {
      whatsappSync.clear()
      smsSync.clear()
    },
  }

  /**
   * Mientras se leen las carpetas o corre el cruce, la tabla está cambiando.
   *
   * `refreshing` cubre la relectura a mano, que deja el estado en `'ready'`
   * para no vaciar la tabla; sin ella el botón no se enteraba de nada hasta
   * que arrancaba el cruce.
   */
  const isRefreshing =
    sharePoint.status === 'loading' || sharePoint.refreshing || realbotSync.running

  /**
   * El botón «Actualizar» del panel: rehace la tabla entera, a mano.
   *
   * Primero se olvida lo ya revisado en la sesión —si no, el cruce se saltaría
   * todos los archivos que ya miró y el botón no haría nada visible— y después
   * se releen las carpetas sin caché. Al llegar esa lectura, con su hora nueva,
   * el cruce contra RealBot e Inalambria arranca desde cero.
   */
  const handleRefresh = useCallback(() => {
    whatsappSync.reset()
    smsSync.reset()

    void sharePoint.refresh(true)
  }, [whatsappSync, smsSync, sharePoint])

  /**
   * El «Actualizar» de Novedades: solo relee las carpetas, sin caché.
   *
   * No toca el cruce contra las plataformas —eso es cosa del panel— porque ahí
   * lo único que importa es si entró un archivo.
   */
  const handleRefreshNovedades = useCallback(() => {
    void sharePoint.refresh(true)
    void basePlana.refresh(true)
    void activosOt.refresh(true)
  }, [sharePoint, basePlana, activosOt])

  /**
   * Novedades no espera al sondeo: la API avisa en cuanto SharePoint cambia.
   *
   * El aviso llega por /api/events y trae el archivo dentro, así que aquí no
   * se vuelve a pedir nada: se mete lo que llegó y se pinta en el momento.
   * Volver a pedir /api/folders sería casi un mega de JSON y una vuelta entera
   * de más para un dato que ya tenemos en la mano.
   *
   * El sondeo de abajo se queda como estaba: es el respaldo si el aviso no
   * llega, y es lo único que vuelve a cruzar el panel contra las plataformas,
   * que cambian por su cuenta sin tocar SharePoint.
   */
  useSharePointEvents(
    useCallback(
      (cambios: CambioEmpujado[]) => {
        // Las dos carpetas sueltas van por su lado: lo que sea de ellas no es
        // un envío y no puede entrar por las tablas del panel
        sharePoint.aplicarCambios(
          cambios.filter(
            (cambio) =>
              cambio.folderId !== 'BASE-PLANA' &&
              cambio.folderId !== 'ACTIVOS-OT',
          ),
        )

        basePlana.aplicarCambios(
          cambios.filter((cambio) => cambio.folderId === 'BASE-PLANA'),
        )

        activosOt.aplicarCambios(
          cambios.filter((cambio) => cambio.folderId === 'ACTIVOS-OT'),
        )
      },
      [sharePoint, basePlana, activosOt],
    ),
  )

  /** Si la pantalla se mantiene sola al día. Se recuerda entre sesiones */
  const [autoRefresh, setAutoRefresh] = useState<boolean>(() => {
    return localStorage.getItem('autoRefresh') !== 'off'
  })

  useEffect(() => {
    localStorage.setItem('autoRefresh', autoRefresh ? 'on' : 'off')
  }, [autoRefresh])

  /**
   * Lectura de fondo, cada pocos segundos y al volver a la pestaña.
   *
   * Va **sin** `force`: dentro de la ventana de caché la API responde con lo
   * que ya tiene, y solo cuando de verdad relee SharePoint cambia la hora de la
   * lectura y con ella se cruzan los archivos nuevos contra las plataformas. Y
   * va sin `reset`, a diferencia del botón: el sondeo mira lo que llegó, no
   * rehace de cero lo que ya está revisado.
   */
  useAutoRefresh(
    useCallback(() => {
      void sharePoint.refresh()
    }, [sharePoint]),
    { enabled: autoRefresh },
  )

  const pendingSends = useMemo(
    () => filteredSends.filter((send) => !send.done),
    [filteredSends],
  )

  const doneSends = useMemo(
    () => filteredSends.filter((send) => send.done),
    [filteredSends],
  )

  /**
   * Lo enviado por cada canal, que es lo que va debajo del cuadro de LISTO.
   *
   * Sale de `doneSends` y no de todos los filtrados: la cantidad solo se
   * conoce al marcar el envío —ahí se lee lo que reporta la plataforma— así
   * que sumar los pendientes daría un número inventado.
   */
  const totalWhatsApp = useMemo(
    () => totalEnviado(doneSends, 'WhatsApp'),
    [doneSends],
  )

  const totalSMS = useMemo(() => totalEnviado(doneSends, 'SMS'), [doneSends])

  /**
   * Cuántos lotes hay en SharePoint por canal y por día.
   *
   * Es lo que permite cruzar por número de lote: si ese día hay 10 lotes de
   * WhatsApp y RealBot reporta 10 envíos, el lote 4 es el cuarto envío. Cuando
   * los números no cuadran no se usa el lote y se pregunta.
   *
   * Va por canal porque los SMS y los WhatsApp de un mismo día son tandas
   * distintas: contarlos juntos rompería la correspondencia de los dos.
   */
  const batchesByDate = useMemo(() => {
    const counts = new Map<string, number>()

    for (const send of allSends) {
      if (!send.batch) continue

      const key = `${send.channel}|${send.date}`

      counts.set(key, (counts.get(key) ?? 0) + 1)
    }

    return counts
  }, [allSends])

  /** Envíos de RealBot ya asignados: ninguno puede quedar en dos archivos */
  const usedJobIds = useMemo(() => {
    return new Set(
      Object.values(tracking.entries)
        .map((entry) => entry.jobId)
        .filter((id): id is string => Boolean(id)),
    )
  }, [tracking.entries])

  /**
   * Marca con lo que reporta RealBot: la hora del último mensaje del envío y
   * la cantidad que salió bien. Si de 129 destinatarios uno falló, al
   * seguimiento van 128, no 129.
   *
   * El detalle se pide aparte para traer qué números fallaron; si esa consulta
   * no sale, el envío se marca igual con lo que ya trae el historial.
   */
  const markWithBulkSend = async (
    send: SendRecord,
    job: BulkSend,
    /** Los celulares del archivo, si ya se leyeron para elegir el envío */
    phones?: string[],
  ) => {
    const platform = platformFor(send.channel)

    const respuesta = platform?.fetchDetail
      ? await platform.fetchDetail(job.jobId, job.date).catch(() => null)
      : null

    // Con un detalle corto —el panel a veces publica menos mensajes de los que
    // dice el envío— manda el resumen: es preferible a repartir a ciegas
    const detail = isDetailComplete(job, respuesta) ? respuesta : null

    const celulares =
      phones ??
      (platform?.fetchPhones && send.fileName
        ? ((await fileActions.phonesOf(send).catch(() => null)) ?? [])
        : [])

    // Los del archivo que no llegaron a tener mensaje: la plataforma no los
    // cuenta como fallidos, pero para la operación son lo mismo
    const sinMensaje = missingRecipients(celulares, detail?.phones)

    tracking.markDone(send.id, detail?.successCount ?? job.successCount, {
      sentAt: detail?.sentAt ?? job.sentAt,
      timeSource: detail?.timeSource ?? job.timeSource,
      jobId: job.jobId,
      errorCount: (detail?.errorCount ?? job.errorCount) + sinMensaje.length,
      errorRows: [...(detail?.errorRows ?? []), ...sinMensaje],
    })
  }

  /**
   * Al marcar como listo se lee el archivo para contar sus filas: esa es la
   * cantidad que va al Excel de seguimiento.
   *
   * En los canales que tienen plataforma —WhatsApp por RealBot, SMS por
   * Inalambria— además se le pregunta a qué hora salió esa base. Si un solo
   * envío del día coincide en cantidad, se toma su hora sin preguntar; si hay
   * varios, se abre el diálogo para elegir.
   */
  const handleToggleDone = async (send: SendRecord) => {
    if (send.done) {
      tracking.unmarkDone(send.id)
      return
    }

    const counted =
      isLive && send.fileName ? await fileActions.countRowsOf(send) : null

    const quantity = counted ?? send.quantity ?? null

    const platform = platformFor(send.channel)

    // Voice y Blaster no salen por ninguna plataforma: queda la hora del marcado
    if (!platform) {
      tracking.markDone(send.id, quantity)
      return
    }

    try {
      const jobs = await platform.fetchSends(send.date)

      const candidates = matchBulkSends(
        send,
        quantity,
        jobs,
        usedJobIds,
        batchesByDate.get(`${send.channel}|${send.date}`) ?? null,
      )

      // Se marca solo cuando no queda duda: la cantidad cuadra exacta con un
      // único envío, o los números del archivo confirman cuál fue. Si el
      // envío no se puede confirmar se pregunta, que es mejor que dejar el
      // seguimiento con la cantidad de la base de otro
      const celulares =
        platform.fetchPhones && send.fileName
          ? ((await fileActions.phonesOf(send).catch(() => null)) ?? [])
          : []

      const elegido = await resolveBulkSend({
        candidates,
        quantity,
        phones: celulares,
        fetchPhones: platform.fetchPhones,
      })

      if (elegido) {
        await markWithBulkSend(send, elegido, celulares)
        return
      }

      // Con un envío del día todavía a medias no se puede adivinar cuál lote
      // es cuál: ni la hora del último mensaje ni la cantidad son definitivas
      const enCurso = unfinishedThatDay(send, jobs)

      if (enCurso) {
        setRealbotError(
          `Todavía hay un envío de ese día a medias: va en ${enCurso.sent} ` +
            `de ${enCurso.total}. Espera a que llegue al último mensaje y ` +
            'vuelve a marcarlo.',
        )

        return
      }

      if (candidates.length > 0) {
        setRealbotTarget({ send, quantity, candidates })
        return
      }

      // La plataforma no reporta envíos ese día: queda la hora del marcado
      tracking.markDone(send.id, quantity)
    } catch (cause) {
      // Con la API vieja no se marca nada: quedaría con las filas del archivo
      // en vez de con las que salieron bien
      if (cause instanceof RealbotOutdatedError) {
        setRealbotError(cause.message)
        return
      }

      // Sin credenciales de la plataforma se marca con la hora del marcado y
      // no se avisa nada: es como funcionaba antes de conectarlas
      if (cause instanceof PlatformNotConfiguredError) {
        tracking.markDone(send.id, quantity)
        return
      }

      const motivo =
        cause instanceof Error
          ? cause.message
          : `No se pudo consultar ${platform.label}.`

      setRealbotError(
        `${motivo} El envío quedó marcado con la hora del marcado, no con la ` +
          'que reporta la plataforma.',
      )

      tracking.markDone(send.id, quantity)
    }
  }

  /** El usuario eligió (o descartó) el envío de RealBot del diálogo */
  const handleConfirmRealbot = (bulkSend: BulkSend | null) => {
    const target = realbotTarget

    setRealbotTarget(null)

    if (!target) return

    if (bulkSend) {
      void markWithBulkSend(target.send, bulkSend)
      return
    }

    tracking.markDone(target.send.id, target.quantity)
  }

  const handleConfirmBatch = (parts: number, format: ExportFormat) => {
    const target = batchTarget

    setBatchTarget(null)

    if (target) {
      void fileActions.downloadBatches(target, parts, format)
    }
  }

  const tableHandlers = {
    canUseFiles: isLive,
    busyId: fileActions.busyId,
    onToggleDone: (send: SendRecord) => void handleToggleDone(send),
    onCampaignChange: (send: SendRecord, value: string) =>
      tracking.setCampaign(send.id, value),
    onDownload: (send: SendRecord) => void fileActions.downloadOriginal(send),
    onDownloadCsv: (send: SendRecord) => void fileActions.downloadAs(send, 'csv'),
    onSplit: (send: SendRecord) => setBatchTarget(send),
  }

  return (
    // La ventana no hace scroll: lo hace el <main> de adentro. Así el menú
    // lateral y el encabezado quedan siempre a la vista.
    <div
      className={`h-screen overflow-hidden flex transition-colors duration-300 ${
        darkMode
          ? 'bg-[#0b0f19] text-white'
          : 'bg-slate-100 text-slate-800'
      }`}
    >

      {/* Menú lateral */}
      <Sidebar page={page} onNavigate={setPage} />

      <div className="flex-1 flex flex-col min-w-0 overflow-hidden">

        {/* Encabezado */}
        <div className="shrink-0">
          <Header
            darkMode={darkMode}
            toggleDarkMode={toggleDarkMode}
            unread={watch.unread}
            onOpenNovedades={() => setPage('novedades')}
            basePlanaUrl={basePlana.url}
            activosOtUrl={activosOt.url}
          />
        </div>

        <main className="p-8 flex-1 overflow-y-auto">

          {page === 'novedades' && (
            <Novedades
              darkMode={darkMode}
              folders={watchedFolders}
              watch={watch}
              refreshing={sharePoint.refreshing}
              error={sharePoint.error}
              lastSync={sharePoint.lastSync}
              onRefresh={handleRefreshNovedades}
              fetchFileBuffer={sharePoint.fetchFileBuffer}
            />
          )}

          {page === 'rpa-excel' && (
            <RpaExcel
              darkMode={darkMode}
              fetchFileBuffer={sharePoint.fetchFileBuffer}
              uploadSibling={sharePoint.uploadSibling}
            />
          )}

          {page === 'tipificaciones' && <Tipificaciones darkMode={darkMode} />}

          {page === 'cortes' && <Cortes darkMode={darkMode} />}

          {page === 'wasapi' && (
            <Wasapi
              darkMode={darkMode}
              sends={allSends}
              fetchFileBuffer={sharePoint.fetchFileBuffer}
            />
          )}

          {/* El panel se queda montado al pasar a RPA Excel, para no volver a
              leer SharePoint al regresar. Con `contents` el div no cuenta para
              la maquetación: los hijos siguen espaciados igual que antes. */}
          <div className={page === 'dashboard' ? 'contents' : 'hidden'}>
            {/* Título */}
            <div className="mb-8 flex flex-wrap items-start justify-between gap-4">

              <div>
                <h1
                  className={`text-2xl font-bold transition-colors ${
                    darkMode
                      ? 'text-white'
                      : 'text-slate-900'
                  }`}
                >
                  Control de Envíos de Mensajes
                </h1>

                <p
                  className={`mt-1 transition-colors ${
                    darkMode
                      ? 'text-slate-400'
                      : 'text-slate-500'
                  }`}
                >
                  {isLive
                    ? 'Datos leídos de las carpetas de SharePoint.'
                    : 'Datos de ejemplo. Conéctate a SharePoint para ver los envíos reales.'}

                  {sharePoint.lastSync &&
                    ` Actualizado ${sharePoint.lastSync.toLocaleTimeString('es-CO')}`}

                  {sharePoint.lastSync && (autoRefresh ? ', al día solo.' : '.')}
                </p>
              </div>

              <div className="shrink-0 flex items-center gap-3">

                {/* Deja de sondear, para cuando se quiera mirar la tabla
                    quieta mientras se marca a mano */}
                <label
                  className={`flex items-center gap-2 text-sm cursor-pointer transition-colors ${
                    darkMode
                      ? 'text-slate-400 hover:text-slate-200'
                      : 'text-slate-500 hover:text-slate-700'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={autoRefresh}
                    onChange={(event) => setAutoRefresh(event.target.checked)}
                    className="h-4 w-4 rounded accent-blue-600 cursor-pointer"
                  />

                  Automático
                </label>

                {/* El atajo a las carpetas de SharePoint vive ahora en el
                    encabezado, para tenerlo en todos los módulos y no solo
                    aquí */}

                <button
                  onClick={handleRefresh}
                  disabled={isRefreshing}
                  className={`px-4 py-2 text-sm font-medium rounded-lg border transition-colors inline-flex items-center gap-2 disabled:opacity-50 disabled:cursor-not-allowed ${
                    darkMode
                      ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
                      : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
                  }`}
                >
                  {isRefreshing && <SpinnerIcon className="h-4 w-4" />}

                  {isRefreshing ? 'Actualizando…' : 'Actualizar'}
                </button>

              </div>

            </div>

        

            {/* Resultado de la detección automática de envíos de RealBot */}
            {realbotSync.running && (
              <div className="mb-6 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#111827] px-5 py-3">
                <p className="text-sm text-slate-600 dark:text-slate-300">
                  Buscando en RealBot e Inalambria cuáles bases ya se enviaron…
                </p>
              </div>
            )}

            {!realbotSync.running && realbotSync.matched > 0 && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-green-200 dark:border-green-900/60 bg-green-50 dark:bg-green-950/40 px-5 py-3">
                <p className="text-sm text-green-800 dark:text-green-200">
                  {realbotSync.matched === 1
                    ? '1 envío quedó con la hora y la cantidad que reporta su plataforma.'
                    : `${realbotSync.matched} envíos quedaron con la hora y la cantidad que reporta su plataforma.`}

                  {realbotSync.ambiguous > 0 &&
                    ` Otros ${realbotSync.ambiguous} tienen varios envíos posibles ese día: márcalos a mano para elegir cuál es.`}
                </p>

                <button
                  onClick={realbotSync.clear}
                  className="text-sm font-medium text-green-800 dark:text-green-200 hover:underline shrink-0"
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* El envío va a medias, o RealBot no respondió */}
            {realbotError && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-amber-200 dark:border-amber-900/60 bg-amber-50 dark:bg-amber-950/40 px-5 py-3">
                <p className="text-sm text-amber-800 dark:text-amber-200">
                  {realbotError}
                </p>

                <button
                  onClick={() => setRealbotError(null)}
                  className="text-sm font-medium text-amber-800 dark:text-amber-200 hover:underline shrink-0"
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* Cómo salió la subida de los lotes a SharePoint */}
            {fileActions.upload && (
              <div
                className={`mb-6 flex items-start justify-between gap-4 rounded-xl border px-5 py-3 ${
                  fileActions.upload.fallidos.length
                    ? 'border-amber-200 dark:border-amber-900/60 bg-amber-50 dark:bg-amber-950/40'
                    : 'border-green-200 dark:border-green-900/60 bg-green-50 dark:bg-green-950/40'
                }`}
              >
                <div
                  className={`text-sm ${
                    fileActions.upload.fallidos.length
                      ? 'text-amber-800 dark:text-amber-200'
                      : 'text-green-800 dark:text-green-200'
                  }`}
                >
                  <p>
                    {fileActions.upload.subidos === fileActions.upload.total
                      ? `Los ${fileActions.upload.total} lotes quedaron en SharePoint, en la carpeta de la base original.`
                      : `${fileActions.upload.subidos} de ${fileActions.upload.total} lotes quedaron en SharePoint.`}
                  </p>

                  {fileActions.upload.fallidos.length > 0 && (
                    <ul className="mt-2 space-y-1">
                      {fileActions.upload.fallidos.map((fallido) => (
                        <li key={fallido.name}>
                          <span className="font-medium">{fallido.name}</span>
                          {': '}
                          {fallido.motivo}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>

                <button
                  onClick={fileActions.clearUpload}
                  className={`text-sm font-medium hover:underline shrink-0 ${
                    fileActions.upload.fallidos.length
                      ? 'text-amber-800 dark:text-amber-200'
                      : 'text-green-800 dark:text-green-200'
                  }`}
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* Error al procesar un archivo */}
            {fileActions.error && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-5 py-3">
                <p className="text-sm text-red-700 dark:text-red-300">
                  {fileActions.error}
                </p>

                <button
                  onClick={fileActions.clearError}
                  className="text-sm font-medium text-red-700 dark:text-red-300 hover:underline shrink-0"
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* Filtros y tablas */}
            <div className="space-y-6">

              {/* Pendientes, con los filtros en la misma tarjeta */}
              <SendTable
                title="Envíos registrados"
                subtitle={`${pendingSends.length} pendientes por marcar`}
                sends={pendingSends}
                emptyMessage="No hay envíos pendientes con los filtros seleccionados."
                panel={
                  <SendFilters
                    filters={filters}
                    groups={groups}
                    matched={filteredSends.length}
                    total={allSends.length}
                    onChange={updateFilters}
                    onClear={() => setFilters(emptyFilters)}
                  />
                }
                {...tableHandlers}
              />

              {/* Marcados como listos */}
              <SendTable
                title="LISTO"
                subtitle={`${doneSends.length} envíos marcados como listos`}
                sends={doneSends}
                emptyMessage="Marca un envío como listo para que aparezca aquí."
                toolbar={
                  <TrackingExport
                    sends={doneSends}
                    selected={trackingSelection}
                    onChange={setTrackingSelection}
                  />
                }
                {...tableHandlers}
              />

              {/* La hoja del seguimiento, antes de bajarla */}
              <TrackingPanel sends={doneSends} selected={trackingSelection} />

              {/* Cuánto salió por cada canal, de lo que está marcado listo */}
              <SentTotals
                darkMode={darkMode}
                whatsApp={totalWhatsApp}
                sms={totalSMS}
              />

              <SharePointFolders
                status={sharePoint.status}
                error={sharePoint.error}
                filesByFolder={sharePoint.filesByFolder}
                folderErrors={sharePoint.folderErrors}
                lastSync={sharePoint.lastSync}
                onRefresh={handleRefresh}
              />

            </div>
          </div>

        </main>

      </div>

      {/* Elegir a cuál envío de RealBot corresponde el archivo */}
      {realbotTarget && (
        <RealbotPicker
          send={realbotTarget.send}
          quantity={realbotTarget.quantity}
          candidates={realbotTarget.candidates}
          onClose={() => handleConfirmRealbot(null)}
          onConfirm={handleConfirmRealbot}
        />
      )}

      {/* Diálogo de división en lotes */}
      {batchTarget && (
        <BatchDialog
          send={batchTarget}
          onClose={() => setBatchTarget(null)}
          onConfirm={handleConfirmBatch}
        />
      )}

    </div>
  )
}

export default App
