import { useState } from 'react'

import { stripExtension } from '../services/download'
import type { SendRecord } from '../data/sends'
import type { ExportFormat } from '../hooks/useFileActions'

const PRESETS = [2, 3, 4, 5, 6]

interface BatchDialogProps {
  send: SendRecord
  onClose: () => void
  onConfirm: (parts: number, format: ExportFormat) => void
}

/** Elige en cuántas partes se divide el archivo y en qué formato salen */
function BatchDialog({ send, onClose, onConfirm }: BatchDialogProps) {
  const [parts, setParts] = useState(2)

  // Las bases de WhatsApp se entregan en CSV, así que ese es el arranque
  const [format, setFormat] = useState<ExportFormat>(
    send.channel === 'WhatsApp' ? 'csv' : 'xlsx',
  )

  const isValid = Number.isInteger(parts) && parts >= 2 && parts <= 100

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 px-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-md bg-white dark:bg-[#111827] rounded-xl shadow-xl"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
          <h3 className="font-semibold text-slate-800 dark:text-slate-100">
            Dividir en lotes
          </h3>

          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1 truncate">
            {send.fileName}
          </p>
        </div>

        <div className="p-5 space-y-5">

          {/* Cantidad de partes */}
          <div>
            <label className="block text-sm font-medium text-slate-700 dark:text-slate-200 mb-2">
              Cantidad de partes
            </label>

            <div className="flex flex-wrap items-center gap-2">
              {PRESETS.map((preset) => (
                <button
                  key={preset}
                  onClick={() => setParts(preset)}
                  className={`w-10 h-10 rounded-lg border text-sm font-medium transition-colors ${
                    parts === preset
                      ? 'bg-blue-700 border-blue-700 text-white'
                      : 'border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                  }`}
                >
                  {preset}
                </button>
              ))}

              <input
                type="number"
                min="2"
                max="100"
                value={parts}
                onChange={(event) => setParts(Number(event.target.value))}
                className="w-24 border border-slate-300 dark:border-slate-700 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
              />
            </div>

            <p className="text-xs text-slate-500 dark:text-slate-400 mt-2">
              Las filas se reparten en partes iguales. El encabezado se copia
              en cada lote.
            </p>
          </div>

          {/* Formato de salida */}
          <div>
            <label className="block text-sm font-medium text-slate-700 dark:text-slate-200 mb-2">
              Formato de cada lote
            </label>

            <div className="flex gap-2">
              <button
                onClick={() => setFormat('xlsx')}
                className={`flex-1 px-3 py-2 rounded-lg border text-sm font-medium transition-colors ${
                  format === 'xlsx'
                    ? 'bg-blue-700 border-blue-700 text-white'
                    : 'border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                }`}
              >
                Excel (.xlsx)
              </button>

              <button
                onClick={() => setFormat('csv')}
                className={`flex-1 px-3 py-2 rounded-lg border text-sm font-medium transition-colors ${
                  format === 'csv'
                    ? 'bg-blue-700 border-blue-700 text-white'
                    : 'border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                }`}
              >
                CSV UTF-8
              </button>
            </div>
          </div>

          <div className="rounded-lg bg-slate-50 dark:bg-[#0f172a] border border-slate-200 dark:border-slate-800 px-3 py-2.5 space-y-1">
            <p className="text-xs text-slate-600 dark:text-slate-300">
              Se llaman «{stripExtension(send.fileName ?? 'archivo')} Lote1»,
              Lote2, y así según las partes.
            </p>

            <p className="text-xs text-slate-600 dark:text-slate-300">
              Bajan juntos en un .zip <span className="font-medium">y</span> se
              suben a SharePoint, a la misma carpeta de la base original.
            </p>
          </div>

        </div>

        <div className="px-5 py-4 border-t border-slate-200 dark:border-slate-800 flex justify-end gap-2">
          <button
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium rounded-lg text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            Cancelar
          </button>

          <button
            onClick={() => onConfirm(parts, format)}
            disabled={!isValid}
            className="px-4 py-2 text-sm font-semibold rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50"
          >
            Dividir y descargar
          </button>
        </div>
      </div>
    </div>
  )
}

export default BatchDialog
