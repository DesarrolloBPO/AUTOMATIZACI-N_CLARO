import { useMemo } from 'react'

import { trackingPreview } from '../services/trackingExport'
import type { TrackingColumnKey } from '../services/trackingExport'
import type { SendRecord } from '../data/sends'

interface TrackingPanelProps {
  /** Los envíos marcados como listos, que son los que van al seguimiento */
  sends: SendRecord[]
  /** Las columnas elegidas para el Excel, las mismas que se muestran aquí */
  selected: TrackingColumnKey[]
}

/** Los rótulos del bloque de totales vienen pegados: «WhatsAppRecuperacion» */
function separar(label: string) {
  return label.replace(/([a-z])([A-Z])/g, '$1 $2')
}

/**
 * El seguimiento, tal como va a quedar en el Excel.
 *
 * La hoja se bajaba a ciegas: había que abrir el archivo para ver si estaba
 * completo, y si faltaba una base o sobraba una columna tocaba volver a
 * generarlo. Aquí se ve antes de descargar, con las mismas columnas, el mismo
 * orden —del envío más viejo al más nuevo— y el mismo bloque de totales que
 * lleva la plantilla a la derecha.
 */
function TrackingPanel({ sends, selected }: TrackingPanelProps) {
  const hoja = useMemo(
    () => trackingPreview(sends, selected),
    [sends, selected],
  )

  return (
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl">

      <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
        <h2 className="font-semibold text-slate-900 dark:text-white">
          Seguimiento
        </h2>

        <p className="text-sm text-slate-500 dark:text-slate-400">
          La hoja del Excel de seguimiento, como va a salir.

          {hoja.rows.length > 0 &&
            ` ${hoja.rows.length} ${
              hoja.rows.length === 1 ? 'envío' : 'envíos'
            }, del más antiguo al más reciente.`}
        </p>
      </div>

      {/* El bloque de totales que la plantilla lleva a la derecha de la hoja */}
      <div className="px-5 py-4 grid gap-3 grid-cols-2 lg:grid-cols-4 border-b border-slate-200 dark:border-slate-800">
        {hoja.totals.map((total) => (
          <div
            key={total.label}
            className="rounded-lg border border-slate-200 dark:border-slate-800 px-4 py-3"
          >
            <p className="text-[11px] uppercase tracking-wide text-slate-500 dark:text-slate-400">
              {separar(total.label)}
            </p>

            <p className="mt-1 text-xl font-semibold tabular-nums text-slate-900 dark:text-white">
              {/* Un guion, y no un cero: no es que no saliera nada, es que
                  ninguna base de ese canal trae cantidad */}
              {total.total === null ? '—' : total.total.toLocaleString('es-CO')}
            </p>
          </div>
        ))}
      </div>

      {hoja.rows.length === 0 ? (
        <p className="px-5 py-8 text-sm text-center text-slate-400 dark:text-slate-500">
          Marca un envío como listo para que aparezca aquí.
        </p>
      ) : (
        <div className="overflow-auto max-h-[28rem]">
          <table className="w-full text-sm border-collapse">

            {/* El encabezado va del azul de la plantilla, para que el panel se
                lea como la hoja que se descarga */}
            <thead className="sticky top-0 z-10 bg-[#002060] text-white">
              <tr>
                {hoja.columns.map((column) => (
                  <th
                    key={column.key}
                    className="text-left font-semibold px-4 py-2.5 whitespace-nowrap"
                  >
                    {column.label}
                  </th>
                ))}
              </tr>
            </thead>

            <tbody>
              {hoja.rows.map((row) => (
                <tr
                  key={row.id}
                  className="border-t border-slate-100 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/60"
                >
                  {row.cells.map((cell, indice) => (
                    <td
                      key={hoja.columns[indice].key}
                      className="px-4 py-2 text-slate-700 dark:text-slate-200 whitespace-nowrap tabular-nums"
                    >
                      {cell}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>

          </table>
        </div>
      )}

    </div>
  )
}

export default TrackingPanel
