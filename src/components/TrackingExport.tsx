import { useState } from 'react'

import {
  buildTrackingWorkbook,
  trackingColumns,
  trackingFileName,
} from '../services/trackingExport'
import type { TrackingColumnKey } from '../services/trackingExport'
import { saveBlob } from '../services/download'
import type { SendRecord } from '../data/sends'

interface TrackingExportProps {
  sends: SendRecord[]
  /**
   * Las columnas elegidas.
   *
   * Viven fuera porque el panel de seguimiento muestra la misma hoja: lo que
   * se marca aquí es lo que se ve allá y lo que trae el archivo.
   */
  selected: TrackingColumnKey[]
  onChange: (selected: TrackingColumnKey[]) => void
}

/** Descarga del Excel de seguimiento, con las columnas que el usuario elija */
function TrackingExport({ sends, selected, onChange }: TrackingExportProps) {
  const [isOpen, setIsOpen] = useState(false)

  const toggle = (key: TrackingColumnKey) => {
    onChange(
      selected.includes(key)
        ? selected.filter((item) => item !== key)
        : [...selected, key],
    )
  }

  const [isExporting, setIsExporting] = useState(false)

  const handleExport = async () => {
    setIsExporting(true)

    try {
      const blob = await buildTrackingWorkbook(sends, selected)

      saveBlob(blob, trackingFileName(new Date()))
    } finally {
      setIsExporting(false)
    }
  }

  return (
    <div className="flex items-start gap-2">

      {/* Selector de columnas */}
      <div className="relative">
        <button
          onClick={() => setIsOpen((previous) => !previous)}
          className="px-3 py-2 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60"
        >
          Columnas ({selected.length})
        </button>

        {isOpen && (
          <>
            {/* Capa para cerrar al hacer clic afuera */}
            <div
              className="fixed inset-0 z-10"
              onClick={() => setIsOpen(false)}
            />

            <div className="absolute right-0 mt-2 z-20 w-56 bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-lg shadow-lg p-2">
              <p className="px-2 py-1 text-xs text-slate-500 dark:text-slate-400">
                Qué aparece en el panel y en el Excel
              </p>

              {trackingColumns.map((column) => (
                <label
                  key={column.key}
                  className="flex items-center gap-2 px-2 py-1.5 rounded hover:bg-slate-50 dark:hover:bg-slate-800/60 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    checked={selected.includes(column.key)}
                    onChange={() => toggle(column.key)}
                    className="w-4 h-4 accent-blue-700"
                  />

                  <span className="text-sm text-slate-700 dark:text-slate-200">
                    {column.label}
                  </span>
                </label>
              ))}
            </div>
          </>
        )}
      </div>

      <button
        onClick={() => void handleExport()}
        disabled={sends.length === 0 || selected.length === 0 || isExporting}
        title={
          sends.length === 0
            ? 'Marca al menos un envío como listo'
            : 'Descargar el Excel de seguimiento'
        }
        className="px-4 py-2 text-sm font-semibold rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50 disabled:cursor-not-allowed"
      >
        {isExporting ? 'Generando…' : 'Descargar seguimiento'}
      </button>
    </div>
  )
}

export default TrackingExport
