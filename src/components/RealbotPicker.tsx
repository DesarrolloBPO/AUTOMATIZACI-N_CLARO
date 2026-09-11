import type { BulkSend } from '../services/realbot'
import { platformFor } from '../services/platforms'
import type { SendRecord } from '../data/sends'

interface RealbotPickerProps {
  send: SendRecord
  /** Filas contadas del archivo, para comparar contra los destinatarios */
  quantity: number | null
  candidates: BulkSend[]
  onClose: () => void
  /** Sin envío elegido queda la hora del marcado, como antes */
  onConfirm: (bulkSend: BulkSend | null) => void
}

/** Qué es la hora que se está mostrando */
function timeLabel(source: BulkSend['timeSource']) {
  if (source === 'created') return 'arranque del envío'
  // En SMS la tanda sale de una: la hora del envío es la hora en que salió
  if (source === 'platform') return 'hora del envío'

  return 'último mensaje'
}

/**
 * Cuál de los envíos de la plataforma corresponde a este archivo.
 *
 * Solo aparece cuando la cantidad no alcanza para decidir: si un solo envío
 * del día tiene los mismos destinatarios que filas tiene el archivo, la app lo
 * toma sola y este diálogo no se muestra.
 */
function RealbotPicker({
  send,
  quantity,
  candidates,
  onClose,
  onConfirm,
}: RealbotPickerProps) {
  const platform = platformFor(send.channel)?.label ?? 'la plataforma'

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 px-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-lg bg-white dark:bg-[#111827] rounded-xl shadow-xl"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
          <h3 className="font-semibold text-slate-800 dark:text-slate-100">
            ¿Cuál envío de {platform} es este archivo?
          </h3>

          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1 truncate">
            {send.fileName ?? send.campaign ?? 'Archivo sin nombre'}
            {quantity !== null && ` · ${quantity.toLocaleString('es-CO')} filas`}
          </p>
        </div>

        <div className="p-5 space-y-2 max-h-80 overflow-auto">
          {candidates.map((item) => {
            const coincide = quantity !== null && item.total === quantity

            return (
              <button
                key={item.jobId}
                onClick={() => onConfirm(item)}
                className="w-full text-left px-4 py-3 rounded-lg border border-slate-200 dark:border-slate-800 hover:border-blue-500 hover:bg-blue-50 transition-colors"
              >
                <div className="flex items-baseline justify-between gap-3">
                  <span className="font-semibold text-slate-800 dark:text-slate-100">
                    {item.time}

                    <span className="ml-1.5 text-xs font-normal text-slate-400 dark:text-slate-500">
                      {timeLabel(item.timeSource)}
                    </span>
                  </span>

                  <span className="text-sm text-slate-500 dark:text-slate-400 truncate">
                    {item.channelName}
                  </span>
                </div>

                <p className="text-sm text-slate-600 dark:text-slate-300 mt-1">
                  {item.successCount.toLocaleString('es-CO')} enviados
                  {' de '}
                  {item.total.toLocaleString('es-CO')}

                  {item.errorCount > 0 && (
                    <span className="ml-2 text-xs font-medium text-red-600 dark:text-red-400">
                      {item.errorCount.toLocaleString('es-CO')} con error
                    </span>
                  )}

                  {coincide && (
                    <span className="ml-2 text-xs font-medium text-green-700 dark:text-green-300">
                      coincide con el archivo
                    </span>
                  )}
                </p>

                {/* En WhatsApp es la plantilla; en SMS, el texto del mensaje */}
                {item.template && (
                  <p className="text-xs text-slate-400 dark:text-slate-500 mt-0.5 truncate">
                    {send.channel === 'SMS'
                      ? item.template
                      : `Plantilla ${item.template}`}
                  </p>
                )}
              </button>
            )
          })}

          {candidates.length === 0 && (
            <p className="text-sm text-slate-500 dark:text-slate-400 text-center py-6">
              {platform} no reporta envíos masivos el {send.date}.
            </p>
          )}
        </div>

        <div className="px-5 py-4 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            Cancelar
          </button>

          <button
            onClick={() => onConfirm(null)}
            className="px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60"
          >
            Usar la hora del marcado
          </button>
        </div>
      </div>
    </div>
  )
}

export default RealbotPicker
