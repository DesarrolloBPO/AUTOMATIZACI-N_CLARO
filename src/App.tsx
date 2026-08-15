import { useCallback, useMemo, useState, useEffect } from 'react'

import Sidebar from './components/Sidebar'
import type { Page } from './components/Sidebar'
import Header from './components/Header'
import RpaExcel from './components/RpaExcel'
import Tipificaciones from './components/Tipificaciones'
import SendFilters from './components/SendFilters'
import { emptyFilters } from './data/filters'
import type { FilterState } from './data/filters'
import SendTable from './components/SendTable'
import SharePointFolders from './components/SharePointFolders'
import BatchDialog from './components/BatchDialog'
import RealbotPicker from './components/RealbotPicker'
import TrackingExport from './components/TrackingExport'
import {
  fetchBulkSendDetail,
  fetchBulkSends,
  matchBulkSends,
  RealbotOutdatedError,
  unfinishedThatDay,
} from './services/realbot'
import type { BulkSend } from './services/realbot'

import { useSharePoint } from './hooks/useSharePoint'
import { useTracking } from './hooks/useTracking'
import { useRealbotSync } from './hooks/useRealbotSync'
import { useFileActions } from './hooks/useFileActions'
import type { ExportFormat } from './hooks/useFileActions'
import { sends as mockSends } from './data/sends'
import type { SendRecord } from './data/sends'

/** Hora local en formato HH:mm:ss a partir de una fecha ISO */
function timeOf(iso: string) {
  const date = new Date(iso)
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
}

function App() {
  /** Pantalla que se está viendo, la que elige el menú lateral */
  const [page, setPage] = useState<Page>('dashboard')

  const [filters, setFilters] = useState<FilterState>(emptyFilters)

  const updateFilters = (changes: Partial<FilterState>) => {
    setFilters((previous) => ({ ...previous, ...changes }))
  }

  // Conexión con SharePoint por Microsoft Graph
  const sharePoint = useSharePoint()
  const tracking = useTracking()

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

  /** Archivo de WhatsApp para el que hay que elegir el envío de RealBot */
  const [realbotTarget, setRealbotTarget] = useState<{
    send: SendRecord
    quantity: number | null
    candidates: BulkSend[]
  } | null>(null)

  /** RealBot sin configurar o con el token vencido: se avisa una sola vez */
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
   * Cada vez que se leen las carpetas, los envíos de WhatsApp que RealBot ya
   * reporta pasan solos a LISTO, con su hora real.
   */
  const realbotSync = useRealbotSync({
    sends: allSends,
    tracking,
    countRowsOf: fileActions.countRowsOf,
    enabled: isLive,
    syncKey: sharePoint.lastSync?.toISOString() ?? null,
  })

  const pendingSends = useMemo(
    () => filteredSends.filter((send) => !send.done),
    [filteredSends],
  )

  const doneSends = useMemo(
    () => filteredSends.filter((send) => send.done),
    [filteredSends],
  )

  /**
   * Sin cantidad conocida las tarjetas cuentan envíos en lugar de sumarlos.
   * La cantidad solo se sabe al marcar como listo, que es cuando se lee el
   * archivo y se cuentan sus filas.
   */
  const hasQuantities = useMemo(() => {
    return filteredSends.some(
      (send) => send.quantity !== null && send.quantity !== undefined,
    )
  }, [filteredSends])

  // Total SMS
  const totalSMS = useMemo(() => {
    const matches = filteredSends.filter((send) => send.channel === 'SMS')

    return hasQuantities
      ? matches.reduce((total, send) => total + (send.quantity ?? 0), 0)
      : matches.length
  }, [filteredSends, hasQuantities])

  // Total WhatsApp
  const totalWhatsApp = useMemo(() => {
    const matches = filteredSends.filter((send) => send.channel === 'WhatsApp')

    return hasQuantities
      ? matches.reduce((total, send) => total + (send.quantity ?? 0), 0)
      : matches.length
  }, [filteredSends, hasQuantities])

  /**
   * Cuántos lotes de WhatsApp hay en SharePoint por cada día.
   *
   * Es lo que permite cruzar por número de lote: si ese día hay 10 lotes y
   * RealBot reporta 10 envíos, el lote 4 es el cuarto envío. Cuando los
   * números no cuadran no se usa el lote y se pregunta.
   */
  const batchesByDate = useMemo(() => {
    const counts = new Map<string, number>()

    for (const send of allSends) {
      if (send.channel !== 'WhatsApp' || !send.batch) continue

      counts.set(send.date, (counts.get(send.date) ?? 0) + 1)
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
  const markWithBulkSend = async (send: SendRecord, job: BulkSend) => {
    const detail = await fetchBulkSendDetail(job.jobId, job.date).catch(
      () => null,
    )

    tracking.markDone(send.id, detail?.successCount ?? job.successCount, {
      sentAt: detail?.sentAt ?? job.sentAt,
      timeSource: detail?.timeSource ?? job.timeSource,
      jobId: job.jobId,
      errorCount: detail?.errorCount ?? job.errorCount,
      errorRows: detail?.errorRows ?? [],
    })
  }

  /**
   * Al marcar como listo se lee el archivo para contar sus filas: esa es la
   * cantidad que va al Excel de seguimiento.
   *
   * En WhatsApp además se le pregunta a RealBot a qué hora salió esa base. Si
   * un solo envío del día coincide en cantidad, se toma su hora sin preguntar;
   * si hay varios, se abre el diálogo para elegir.
   */
  const handleToggleDone = async (send: SendRecord) => {
    if (send.done) {
      tracking.unmarkDone(send.id)
      return
    }

    const counted =
      isLive && send.fileName ? await fileActions.countRowsOf(send) : null

    const quantity = counted ?? send.quantity ?? null

    if (send.channel !== 'WhatsApp') {
      tracking.markDone(send.id, quantity)
      return
    }

    try {
      const jobs = await fetchBulkSends(send.date)

      const candidates = matchBulkSends(
        send,
        quantity,
        jobs,
        usedJobIds,
        batchesByDate.get(send.date) ?? null,
      )

      if (candidates.length === 1) {
        await markWithBulkSend(send, candidates[0])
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

      if (candidates.length > 1) {
        setRealbotTarget({ send, quantity, candidates })
        return
      }

      // RealBot no reporta envíos ese día: queda la hora del marcado
      tracking.markDone(send.id, quantity)
    } catch (cause) {
      // Con la API vieja no se marca nada: quedaría con las filas del archivo
      // en vez de con las que salieron bien
      if (cause instanceof RealbotOutdatedError) {
        setRealbotError(cause.message)
        return
      }

      const motivo =
        cause instanceof Error ? cause.message : 'No se pudo consultar RealBot.'

      setRealbotError(
        `${motivo} El envío quedó marcado con la hora del marcado, no con la ` +
          'del último mensaje.',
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
          />
        </div>

        <main className="p-8 flex-1 overflow-y-auto">

          {page === 'rpa-excel' && (
            <RpaExcel
              darkMode={darkMode}
              fetchFileBuffer={sharePoint.fetchFileBuffer}
              uploadSibling={sharePoint.uploadSibling}
            />
          )}

          {page === 'tipificaciones' && <Tipificaciones darkMode={darkMode} />}

          {/* El panel se queda montado al pasar a RPA Excel, para no volver a
              leer SharePoint al regresar. Con `contents` el div no cuenta para
              la maquetación: los hijos siguen espaciados igual que antes. */}
          <div className={page === 'dashboard' ? 'contents' : 'hidden'}>
            {/* Título */}
            <div className="mb-8">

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
              </p>

            </div>

        

            {/* Resultado de la detección automática de envíos de RealBot */}
            {realbotSync.running && (
              <div className="mb-6 rounded-xl border border-slate-200 bg-white px-5 py-3">
                <p className="text-sm text-slate-600">
                  Buscando en RealBot cuáles bases ya se enviaron…
                </p>
              </div>
            )}

            {!realbotSync.running && realbotSync.matched > 0 && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-green-200 bg-green-50 px-5 py-3">
                <p className="text-sm text-green-800">
                  {realbotSync.matched === 1
                    ? '1 envío quedó con la hora y la cantidad que reporta RealBot.'
                    : `${realbotSync.matched} envíos quedaron con la hora y la cantidad que reporta RealBot.`}

                  {realbotSync.ambiguous > 0 &&
                    ` Otros ${realbotSync.ambiguous} tienen varios envíos posibles ese día: márcalos a mano para elegir cuál es.`}
                </p>

                <button
                  onClick={realbotSync.clear}
                  className="text-sm font-medium text-green-800 hover:underline shrink-0"
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* El envío va a medias, o RealBot no respondió */}
            {realbotError && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-amber-200 bg-amber-50 px-5 py-3">
                <p className="text-sm text-amber-800">
                  {realbotError}
                </p>

                <button
                  onClick={() => setRealbotError(null)}
                  className="text-sm font-medium text-amber-800 hover:underline shrink-0"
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
                    ? 'border-amber-200 bg-amber-50'
                    : 'border-green-200 bg-green-50'
                }`}
              >
                <div
                  className={`text-sm ${
                    fileActions.upload.fallidos.length
                      ? 'text-amber-800'
                      : 'text-green-800'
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
                      ? 'text-amber-800'
                      : 'text-green-800'
                  }`}
                >
                  Cerrar
                </button>
              </div>
            )}

            {/* Error al procesar un archivo */}
            {fileActions.error && (
              <div className="mb-6 flex items-start justify-between gap-4 rounded-xl border border-red-200 bg-red-50 px-5 py-3">
                <p className="text-sm text-red-700">
                  {fileActions.error}
                </p>

                <button
                  onClick={fileActions.clearError}
                  className="text-sm font-medium text-red-700 hover:underline shrink-0"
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
                toolbar={<TrackingExport sends={doneSends} />}
                {...tableHandlers}
              />

              <SharePointFolders
                status={sharePoint.status}
                error={sharePoint.error}
                filesByFolder={sharePoint.filesByFolder}
                folderErrors={sharePoint.folderErrors}
                lastSync={sharePoint.lastSync}
                onRefresh={sharePoint.refresh}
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
