import { useEffect, useMemo, useState } from 'react'
import type { ReactNode } from 'react'

import type { Channel, SendRecord } from '../data/sends'

/** Columnas por las que se puede ordenar el listado */
type SortKey =
  | 'date'
  | 'channel'
  | 'time'
  | 'group'
  | 'campaign'
  | 'fileName'
  | 'quantity'

interface Sort {
  key: SortKey
  direction: 'asc' | 'desc'
}

/** Columnas de la tabla; las que no llevan key no se pueden ordenar */
const columns: { key?: SortKey; label: string; align: 'left' | 'right' }[] = [
  { label: 'Listo', align: 'left' },
  { key: 'date', label: 'Fecha', align: 'left' },
  { key: 'channel', label: 'Canal', align: 'left' },
  { key: 'time', label: 'Hora', align: 'left' },
  { key: 'group', label: 'Grupo', align: 'left' },
  { key: 'campaign', label: 'Campaña', align: 'left' },
  { key: 'fileName', label: 'Archivo', align: 'left' },
  { key: 'quantity', label: 'Cantidad', align: 'right' },
  { label: 'Acciones', align: 'right' },
]

/**
 * Qué números no salieron, para el globo de la celda de cantidad.
 * Sin el detalle a mano queda solo la explicación de por qué la cantidad es
 * menor que las filas del archivo.
 */
function failedTitle(send: SendRecord) {
  const cabecera =
    'No se pudieron enviar, así que no cuentan en la cantidad del seguimiento.'

  const rows = send.errorRows ?? []

  if (rows.length === 0) return cabecera

  return [cabecera, '', ...rows.map((row) => `${row.to} — ${row.error}`)].join(
    '\n',
  )
}

/**
 * Compara dos envíos por la columna elegida, siempre de menor a mayor: la
 * dirección la aplica quien llama. Lo que no tiene valor —campaña sin escribir,
 * cantidad sin contar— queda de primero al ordenar ascendente.
 */
function compare(a: SendRecord, b: SendRecord, key: SortKey) {
  if (key === 'quantity') {
    return (a.quantity ?? -1) - (b.quantity ?? -1)
  }

  // Por fecha se desempata con la hora, que es el orden real de los envíos
  if (key === 'date') {
    return `${a.date} ${a.time}`.localeCompare(`${b.date} ${b.time}`)
  }

  return String(a[key] ?? '').localeCompare(String(b[key] ?? ''), 'es', {
    numeric: true,
  })
}

/** Color de la etiqueta de cada canal */
const channelBadges: Record<Channel, string> = {
  Voice: 'bg-purple-100 text-purple-700',
  SMS: 'bg-blue-100 text-blue-700 dark:text-blue-300',
  Blaster: 'bg-orange-100 text-orange-700',
  WhatsApp: 'bg-green-100 text-green-700 dark:text-green-300',
}

interface CampaignCellProps {
  value: string
  onCommit: (value: string) => void
}

/**
 * Campaña editable. Se guarda al salir del campo o con Enter, no en cada tecla,
 * para no reescribir localStorage con cada pulsación.
 */
function CampaignCell({ value, onCommit }: CampaignCellProps) {
  const [draft, setDraft] = useState(value)

  useEffect(() => setDraft(value), [value])

  return (
    <input
      value={draft}
      onChange={(event) => setDraft(event.target.value)}
      onBlur={() => {
        if (draft !== value) onCommit(draft)
      }}
      onKeyDown={(event) => {
        if (event.key === 'Enter') event.currentTarget.blur()
        if (event.key === 'Escape') setDraft(value)
      }}
      placeholder="Sin campaña"
      className="w-40 bg-transparent border border-transparent hover:border-slate-300 dark:hover:border-slate-600 focus:border-blue-500 rounded px-2 py-1 text-sm text-slate-700 dark:text-slate-200 outline-none transition-colors"
    />
  )
}

interface SendTableProps {
  title: string
  subtitle?: string
  sends: SendRecord[]
  emptyMessage: string
  /** Hay conexión con SharePoint, así que se puede bajar el archivo */
  canUseFiles: boolean
  busyId: string | null
  onToggleDone: (send: SendRecord) => void
  onCampaignChange: (send: SendRecord, value: string) => void
  onDownload: (send: SendRecord) => void
  onDownloadCsv: (send: SendRecord) => void
  onSplit: (send: SendRecord) => void
  /** Controles extra en el encabezado, como el botón de exportar */
  toolbar?: ReactNode
  /** Bloque entre el encabezado y la tabla, como el panel de filtros */
  panel?: ReactNode
}

function SendTable({
  title,
  subtitle,
  sends,
  emptyMessage,
  canUseFiles,
  busyId,
  onToggleDone,
  onCampaignChange,
  onDownload,
  onDownloadCsv,
  onSplit,
  toolbar,
  panel,
}: SendTableProps) {
  const actionClass =
    'px-2 py-1 text-xs font-medium rounded border border-slate-300 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-40 disabled:cursor-not-allowed'

  /**
   * El encabezado va pegado arriba mientras se recorre la lista.
   * El fondo va en cada th y no en el thead: si no, las filas se ven por
   * debajo al hacer scroll.
   */
  const thClass =
    'sticky top-0 z-10 bg-slate-50 dark:bg-[#0f172a] px-5 py-3 text-sm font-medium text-slate-500 dark:text-slate-400'

  /**
   * Criterios de orden, en el orden en que se marcaron: el primero manda y los
   * siguientes solo desempatan. Vacío deja la tabla como viene de SharePoint.
   */
  const [sorts, setSorts] = useState<Sort[]>([])

  const toggleSort = (key: SortKey) => {
    setSorts((previous) => {
      const current = previous.find((item) => item.key === key)

      // Columna nueva: se suma al final, detrás de las que ya estaban
      if (!current) return [...previous, { key, direction: 'asc' }]

      if (current.direction === 'asc') {
        return previous.map((item) =>
          item.key === key ? { ...item, direction: 'desc' as const } : item,
        )
      }

      // Tercer clic: esa columna sale del orden
      return previous.filter((item) => item.key !== key)
    })
  }

  const sorted = useMemo(() => {
    if (sorts.length === 0) return sends

    return [...sends].sort((a, b) => {
      for (const { key, direction } of sorts) {
        const result = compare(a, b, key)

        if (result !== 0) return direction === 'asc' ? result : -result
      }

      return 0
    })
  }, [sends, sorts])

  return (
    // Sin overflow-hidden: los desplegables del encabezado y de los filtros se
    // salen de la tarjeta y quedarían cortados. Las esquinas de abajo las
    // redondea el contenedor del scroll.
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl">
      <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-start justify-between gap-3">
        <div>
          <h2 className="font-semibold text-slate-800 dark:text-slate-100">
            {title}
          </h2>

          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
            {subtitle ?? `${sends.length} registros encontrados`}
          </p>
        </div>

        <div className="flex flex-wrap items-start gap-2">
          {sorts.length > 0 && (
            <button
              onClick={() => setSorts([])}
              title="Volver al orden original"
              className="px-3 py-2 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60"
            >
              Quitar orden ({sorts.length})
            </button>
          )}

          {toolbar}
        </div>
      </div>

      {panel}

      {/* El scroll vive aquí dentro, no en la página */}
      <div className="overflow-auto max-h-[65vh] rounded-b-xl">
        <table className="w-full">
          <thead>
            <tr>
              {columns.map(({ key, label, align }) => {
                const position = key
                  ? sorts.findIndex((item) => item.key === key)
                  : -1

                const active = position === -1 ? null : sorts[position]

                return (
                  <th
                    key={label}
                    className={`${align === 'right' ? 'text-right' : 'text-left'} ${thClass}`}
                  >
                    {key ? (
                      <button
                        onClick={() => toggleSort(key)}
                        title={
                          active
                            ? `Orden ${position + 1}: ${
                                active.direction === 'asc'
                                  ? 'ascendente'
                                  : 'descendente'
                              }. Clic para cambiar o quitar`
                            : `Ordenar por ${label.toLowerCase()}; se suma a las columnas ya ordenadas`
                        }
                        className={`inline-flex items-center gap-1 hover:text-slate-700 dark:hover:text-slate-200 ${
                          active ? 'text-slate-800 dark:text-slate-100' : ''
                        }`}
                      >
                        {label}

                        <span className="text-xs text-slate-400 dark:text-slate-500">
                          {active
                            ? active.direction === 'asc'
                              ? '▲'
                              : '▼'
                            : '⇅'}
                        </span>

                        {/* El número solo hace falta si hay varias columnas */}
                        {active && sorts.length > 1 && (
                          <span className="text-[10px] font-semibold text-blue-700 dark:text-blue-300">
                            {position + 1}
                          </span>
                        )}
                      </button>
                    ) : (
                      label
                    )}
                  </th>
                )
              })}
            </tr>
          </thead>

          <tbody>
            {sorted.map((send) => {
              const isBusy = busyId === send.id
              const hasFile = canUseFiles && Boolean(send.fileName)

              return (
                <tr
                  key={send.id}
                  className="border-t border-slate-100 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/60"
                >
                  <td className="px-5 py-4">
                    <input
                      type="checkbox"
                      checked={Boolean(send.done)}
                      onChange={() => onToggleDone(send)}
                      disabled={isBusy}
                      title={
                        send.done
                          ? 'Devolver a pendientes'
                          : 'Marcar como listo'
                      }
                      className="w-4 h-4 accent-blue-700 cursor-pointer disabled:cursor-wait"
                    />
                  </td>

                  <td className="px-5 py-4 text-sm text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {send.date}
                  </td>

                  <td className="px-5 py-4">
                    <span
                      className={`px-2.5 py-1 rounded-full text-xs font-medium ${channelBadges[send.channel]}`}
                    >
                      {send.channel}
                    </span>
                  </td>

                  <td className="px-5 py-4 text-sm text-slate-700 dark:text-slate-200 whitespace-nowrap">
                    {send.time}

                    {/* De arranque: no se pudo saber cuándo salió el último */}
                    {send.timeSource === 'created' && (
                      <span
                        title={
                          'Es la hora en que arrancó el envío, no la del ' +
                          'último mensaje: RealBot no la guarda y tampoco se ' +
                          'pudo reconstruir de sus conversaciones.'
                        }
                        className="ml-1.5 text-xs text-amber-600 dark:text-amber-400"
                      >
                        aprox.
                      </span>
                    )}

                    {/* Reconstruida del export: sale al minuto, sin segundos */}
                    {send.timeSource === 'export' && (
                      <span
                        title={
                          'Hora del último mensaje del envío, reconstruida de ' +
                          'las conversaciones de RealBot. El dato viene al ' +
                          'minuto, así que los segundos van en 00.'
                        }
                        className="ml-1.5 text-xs text-slate-400 dark:text-slate-500"
                      >
                        al min.
                      </span>
                    )}
                  </td>

                  <td className="px-5 py-4 text-sm text-slate-700 dark:text-slate-200">
                    {send.group}
                  </td>

                  <td className="px-5 py-4">
                    <CampaignCell
                      value={send.campaign ?? ''}
                      onCommit={(value) => onCampaignChange(send, value)}
                    />
                  </td>

                  <td className="px-5 py-4 text-sm max-w-xs">
                    {send.webUrl ? (
                      <a
                        href={send.webUrl}
                        target="_blank"
                        rel="noreferrer"
                        title={send.fileName}
                        className="block truncate text-blue-700 dark:text-blue-300 hover:underline"
                      >
                        {send.fileName}
                      </a>
                    ) : (
                      <span className="text-slate-400 dark:text-slate-500">—</span>
                    )}
                  </td>

                  <td className="px-5 py-4 text-sm font-semibold text-slate-800 dark:text-slate-100 text-right whitespace-nowrap">
                    {send.quantity === null || send.quantity === undefined ? (
                      <span className="text-slate-400 dark:text-slate-500 font-normal">—</span>
                    ) : (
                      send.quantity.toLocaleString('es-CO')
                    )}

                    {/* Los que la plataforma no logró enviar */}
                    {Boolean(send.errorCount) && (
                      <span
                        title={failedTitle(send)}
                        className="block text-xs font-medium text-red-600 dark:text-red-400"
                      >
                        {send.errorCount?.toLocaleString('es-CO')} con error
                      </span>
                    )}
                  </td>

                  <td className="px-5 py-4">
                    <div className="flex items-center justify-end gap-1.5">
                      {isBusy && (
                        <span className="text-xs text-slate-500 dark:text-slate-400">
                          Procesando…
                        </span>
                      )}

                      <button
                        onClick={() => onDownload(send)}
                        disabled={!hasFile || isBusy}
                        title={
                          hasFile
                            ? 'Descargar el archivo original'
                            : 'Requiere conexión con SharePoint'
                        }
                        className={actionClass}
                      >
                        Descargar
                      </button>

                      <button
                        onClick={() => onDownloadCsv(send)}
                        disabled={!hasFile || isBusy}
                        title="Descargar como CSV UTF-8, un campo por columna en Excel"
                        className={`${actionClass} ${
                          send.channel === 'WhatsApp' && hasFile
                            ? 'border-green-300 text-green-700 dark:text-green-300 hover:bg-green-50'
                            : ''
                        }`}
                      >
                        CSV
                      </button>

                      <button
                        onClick={() => onSplit(send)}
                        disabled={!hasFile || isBusy}
                        title="Dividir el archivo en lotes"
                        className={actionClass}
                      >
                        Lotes
                      </button>
                    </div>
                  </td>
                </tr>
              )
            })}

            {sends.length === 0 && (
              <tr>
                <td
                  colSpan={9}
                  className="px-5 py-10 text-center text-slate-500 dark:text-slate-400"
                >
                  {emptyMessage}
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}

export default SendTable
