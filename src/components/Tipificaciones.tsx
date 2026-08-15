import { useMemo, useRef, useState } from 'react'

import { useTipificaciones } from '../hooks/useTipificaciones'
import type { LoadedFile } from '../hooks/useTipificaciones'
import { CHANNELS, columnName, excelColumn } from '../services/tipificaciones'
import type { ColumnMatch } from '../services/tipificaciones'
import { buildReportWorkbook } from '../services/tipificacionesReport'
import { safeFileName, saveBlob } from '../services/download'

interface TipificacionesProps {
  darkMode: boolean
}

const ACCEPT = '.xlsx,.xls,.csv,.txt'

/** Nombre con el que sale el documento si no se cambia */
function defaultName() {
  const today = new Date()
  const pad = (value: number) => String(value).padStart(2, '0')

  return (
    `Interesados ${pad(today.getDate())}-${pad(today.getMonth() + 1)}-` +
    `${today.getFullYear()}`
  )
}

/**
 * Compara las tipificaciones de los Excel de gestión contra el catálogo de la
 * operación y entrega el documento con los interesados marcados.
 *
 * Todo lo que se carga se trata como un solo conjunto de registros: dos lotes
 * de la misma base se gestionaron por separado, pero el resultado es uno.
 */
function Tipificaciones({ darkMode }: TipificacionesProps) {
  const tip = useTipificaciones()

  const [dragging, setDragging] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)

  const [name, setName] = useState(defaultName)
  const [saving, setSaving] = useState(false)
  const [saveError, setSaveError] = useState<string | null>(null)

  const report = tip.report

  /** Las columnas del conjunto, con las candidatas del catálogo primero */
  const candidates = useMemo(
    () => [...tip.columns].sort((a, b) => b.matched - a.matched),
    [tip.columns],
  )

  const download = async () => {
    if (!report) return

    setSaving(true)
    setSaveError(null)

    try {
      saveBlob(
        await buildReportWorkbook(report),
        `${safeFileName(name.trim() || defaultName())}.xlsx`,
      )
    } catch (cause) {
      setSaveError(
        cause instanceof Error
          ? `No se pudo generar el documento: ${cause.message}`
          : 'No se pudo generar el documento.',
      )
    } finally {
      setSaving(false)
    }
  }

  return (
    <div className="space-y-6">

      {/* Título */}
      <div>
        <h1
          className={`text-2xl font-bold transition-colors ${
            darkMode ? 'text-white' : 'text-slate-900'
          }`}
        >
          Tipificaciones
        </h1>

        <p
          className={`mt-1 transition-colors ${
            darkMode ? 'text-slate-400' : 'text-slate-500'
          }`}
        >
          Agrega los Excel de gestión —todos los lotes de la base— y compara sus
          tipificaciones contra el catálogo de la operación.
        </p>
      </div>

      {/* Canal: decide de qué columna se lee y con qué filtro */}
      <div className="bg-white border border-slate-200 rounded-xl p-2 flex gap-2">
        {CHANNELS.map((channel) => (
          <button
            key={channel.id}
            onClick={() => tip.setChannel(channel.id)}
            className={`flex-1 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${
              tip.rules.id === channel.id
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 hover:bg-slate-50'
            }`}
          >
            {channel.label}
          </button>
        ))}
      </div>

      <p className="text-sm text-slate-500 -mt-3">{tip.rules.hint}</p>

      {/* Catálogo */}
      <div className="bg-white border border-slate-200 rounded-xl px-5 py-4">
        <div className="flex flex-wrap items-center gap-3">
          <h2 className="font-semibold text-slate-800">Catálogo</h2>

          {tip.loadingCatalog ? (
            <span className="text-sm text-slate-500">Leyendo…</span>
          ) : (
            <span className="text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded px-2 py-0.5">
              {tip.catalog.length} tipificaciones
            </span>
          )}

          <span className="ml-auto text-xs text-slate-500">
            Sale de <code>public/tipificaciones/catalogo.xlsx</code>: para
            cambiar la lista se reemplaza ese archivo.
          </span>
        </div>

        {tip.catalogError && (
          <p className="mt-3 text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {tip.catalogError}
          </p>
        )}
      </div>

      {/* Archivos */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
          <div>
            <h2 className="font-semibold text-slate-800">
              Archivos de gestión
            </h2>

            <p className="text-sm text-slate-500 mt-1">
              Agrega los que hagan falta: los lotes de una misma base se juntan
              y cuentan como un solo conjunto de registros.
            </p>
          </div>

          {tip.files.length > 0 && (
            <button
              onClick={tip.clear}
              className="text-sm font-medium text-slate-500 hover:text-slate-700 shrink-0"
            >
              Limpiar
            </button>
          )}
        </div>

        <div className="p-5 space-y-4">
          <div
            onDragOver={(event) => {
              event.preventDefault()
              setDragging(true)
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault()
              setDragging(false)
              void tip.add(event.dataTransfer.files)
            }}
            onClick={() => inputRef.current?.click()}
            className={`border-2 border-dashed rounded-lg px-4 py-10 text-center cursor-pointer transition-colors ${
              dragging
                ? 'border-blue-500 bg-blue-50'
                : 'border-slate-300 hover:border-slate-400 hover:bg-slate-50'
            }`}
          >
            <p className="text-sm font-medium text-slate-700">
              {tip.busy ? 'Leyendo los archivos…' : 'Arrastra aquí los Excel'}
            </p>

            <p className="text-xs text-slate-500 mt-1">
              o haz clic para buscarlos · .xlsx, .xls, .csv, .txt
            </p>
          </div>

          <input
            ref={inputRef}
            type="file"
            accept={ACCEPT}
            multiple
            className="hidden"
            onChange={(event) => {
              void tip.add(event.target.files ?? [])
              // Que volver a elegir el mismo archivo dispare el cambio
              event.target.value = ''
            }}
          />

          {tip.files.map((file) => (
            <FileCard
              key={file.key}
              file={file}
              onRemove={() => tip.remove(file.key)}
            />
          ))}

          {report && tip.readable.length > 1 && (
            <p className="text-sm font-medium text-blue-700">
              🧾 {tip.readable.length} archivos leídos como uno solo:{' '}
              {report.registros.toLocaleString('es-CO')} registros y{' '}
              {report.sheet.headers.length} columnas.
            </p>
          )}
        </div>
      </div>

      {/* Qué columnas se están usando */}
      {report && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="font-semibold text-slate-800">Columnas</h2>

            <p className="text-sm text-slate-500 mt-1">
              Se detectan solas. La de tipificaciones es la que se compara con
              el catálogo; la de valor es la que cuenta el resumen, igual que el
              campo que se arrastra a «Valores» en una tabla dinámica.
            </p>
          </div>

          <div className="p-5 space-y-3">
            <ColumnPicker
              label="Tipificaciones (Filas)"
              value={report.tipColumn}
              headers={report.sheet.headers}
              candidates={candidates}
              manual={tip.manual.tipificacion}
              onChange={tip.setTipColumn}
              hint={
                report.tipColumn < 0
                  ? 'Ninguna columna trae tipificaciones del catálogo. Elígela a mano si está ahí.'
                  : `${report.interesados.toLocaleString('es-CO')} filas coinciden con el catálogo`
              }
            />

            <ColumnPicker
              label="Valor (Valores)"
              value={report.valueColumn}
              headers={report.sheet.headers}
              candidates={candidates}
              manual={tip.manual.value}
              onChange={tip.setValueColumn}
              emptyLabel="— contar las filas —"
              hint={
                report.valueColumn < 0
                  ? 'No hay CVAON, number1 ni SUSCRIPTOR: se cuentan las filas.'
                  : `Se cuenta «${report.valueLabel}»`
              }
            />

            {/* El filtro de mayúsculas, que en Voice va puesto */}
            <label className="flex items-start gap-3 cursor-pointer pt-1">
              <input
                type="checkbox"
                checked={tip.rules.onlyUppercase}
                onChange={(event) => tip.setOnlyUppercase(event.target.checked)}
                className="mt-0.5 w-4 h-4 accent-blue-700"
              />

              <span className="text-sm text-slate-700">
                Solo las tipificaciones en MAYÚSCULAS
                <span className="block text-xs text-slate-500">
                  Las que traen alguna minúscula quedan fuera de la dinámica y
                  de las cuentas. Siguen en la hoja de registros.
                  {report.descartadas > 0 &&
                    ` Ahora mismo deja fuera ${report.descartadas.toLocaleString('es-CO')} filas.`}
                </span>
              </span>
            </label>

            {/* Qué valor marca «pasó agente», cuando no es el catálogo */}
            {tip.rules.agentValue !== null && (
              <div className="flex flex-wrap items-center gap-2">
                <label className="text-sm text-slate-700 w-44 shrink-0">
                  Pasaron agente
                </label>

                <input
                  value={tip.rules.agentValue}
                  onChange={(event) => tip.setAgentValue(event.target.value)}
                  className="border border-slate-300 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 w-64"
                />

                <span className="text-xs text-slate-500">
                  Las filas con ese valor exacto. {report.pasaronAgente.toLocaleString('es-CO')} coinciden.
                </span>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Resultado: el número en pantalla y el documento */}
      {report && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="font-semibold text-slate-800">Interesados</h2>

            <p className="text-sm text-slate-500 mt-1">
              {tip.rules.agentValue === null
                ? 'Registros cuya tipificación coincide con el catálogo: contestaron y quedaron tipificados, o sea que pasaron por un agente.'
                : `Los interesados son los que coinciden con el catálogo; los que pasaron agente, los de «${tip.rules.agentValue}».`}
            </p>
          </div>

          <div className="p-5 space-y-5">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              <Stat label="Interesados" value={report.interesados} accent />
              <Stat label="Pasaron agente" value={report.pasaronAgente} accent />
              <Stat label="Registros" value={report.registros} />
              <Stat
                label={
                  report.descartadas > 0
                    ? 'Con minúsculas (fuera)'
                    : 'Sin tipificar'
                }
                value={
                  report.descartadas > 0
                    ? report.descartadas
                    : report.sinTipificar
                }
              />
            </div>

            <div className="rounded-lg bg-slate-50 border border-slate-200 p-4 space-y-3">
              <p className="text-sm text-slate-600">
                El documento sale con dos hojas:{' '}
                <span className="font-medium">Registros</span>, con todas las
                filas de todos los archivos y las de los interesados en rojo, y{' '}
                <span className="font-medium">Resumen</span>, la dinámica de
                tipificación contra la cuenta de «{report.valueLabel}».
              </p>

              <div className="flex flex-wrap items-center gap-2">
                <label className="text-sm text-slate-600">
                  Nombre del documento:
                </label>

                <input
                  value={name}
                  onChange={(event) => setName(event.target.value)}
                  className="flex-1 min-w-56 border border-slate-300 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
                />

                <span className="text-sm text-slate-500">.xlsx</span>

                <button
                  onClick={() => void download()}
                  disabled={saving}
                  className="px-4 py-2 text-sm font-semibold rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50"
                >
                  {saving ? 'Generando…' : 'Descargar documento'}
                </button>
              </div>

              {saveError && (
                <p className="text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
                  {saveError}
                </p>
              )}
            </div>
          </div>
        </div>
      )}

      {/* El resumen, tal como va a la segunda hoja */}
      {report && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="font-semibold text-slate-800">Resumen</h2>

            <p className="text-sm text-slate-500 mt-1">
              Lo mismo que va en la hoja «Resumen» del documento.
            </p>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 border-b border-slate-200">
                <tr>
                  <th className="text-left font-medium text-slate-600 px-5 py-2">
                    Tipificación
                  </th>

                  <th className="text-right font-medium text-slate-600 px-3 py-2 whitespace-nowrap">
                    Cuenta de {report.valueLabel}
                  </th>

                  <th className="text-right font-medium text-slate-600 px-5 py-2">
                    Registros
                  </th>
                </tr>
              </thead>

              <tbody className="divide-y divide-slate-100">
                {report.summary.map((row) => (
                  <tr key={row.key}>
                    <td className="px-5 py-2">
                      {row.label}

                      {!row.inCatalog && (
                        <span className="ml-2 text-[10px] font-medium text-amber-700 bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5">
                          fuera del catálogo
                        </span>
                      )}
                    </td>

                    <td className="px-3 py-2 text-right tabular-nums">
                      {row.count.toLocaleString('es-CO')}
                    </td>

                    <td className="px-5 py-2 text-right tabular-nums text-slate-500">
                      {row.rows.toLocaleString('es-CO')}
                    </td>
                  </tr>
                ))}

                {report.sinTipificar > 0 && (
                  <tr className="text-slate-400">
                    <td className="px-5 py-2">(sin tipificar)</td>

                    <td className="px-3 py-2 text-right tabular-nums">
                      {report.sinTipificarCount.toLocaleString('es-CO')}
                    </td>

                    <td className="px-5 py-2 text-right tabular-nums">
                      {report.sinTipificar.toLocaleString('es-CO')}
                    </td>
                  </tr>
                )}
              </tbody>

              <tfoot className="border-t-2 border-slate-300">
                <tr className="font-semibold text-slate-800">
                  <td className="px-5 py-2">Total general</td>

                  <td className="px-3 py-2 text-right tabular-nums">
                    {report.cantidad.toLocaleString('es-CO')}
                  </td>

                  <td className="px-5 py-2 text-right tabular-nums">
                    {report.registros.toLocaleString('es-CO')}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

    </div>
  )
}

/** Una de las cuatro cuentas de arriba */
function Stat({
  label,
  value,
  accent = false,
}: {
  label: string
  value: number
  accent?: boolean
}) {
  return (
    <div
      className={`rounded-lg border px-4 py-3 ${
        accent ? 'border-blue-200 bg-blue-50' : 'border-slate-200'
      }`}
    >
      <p
        className={`text-2xl font-bold tabular-nums ${
          accent ? 'text-blue-700' : 'text-slate-800'
        }`}
      >
        {value.toLocaleString('es-CO')}
      </p>

      <p className="text-xs text-slate-500 mt-0.5">{label}</p>
    </div>
  )
}

interface ColumnPickerProps {
  label: string
  value: number
  headers: unknown[]
  candidates: ColumnMatch[]
  manual: boolean
  onChange: (column: number | null) => void
  emptyLabel?: string
  hint: string
}

/** Elige una columna del conjunto, con la opción de volver a la detección */
function ColumnPicker({
  label,
  value,
  headers,
  candidates,
  manual,
  onChange,
  emptyLabel = '— ninguna —',
  hint,
}: ColumnPickerProps) {
  return (
    <div className="flex flex-wrap items-center gap-2">
      <label className="text-sm text-slate-700 w-44 shrink-0">{label}</label>

      <select
        value={value}
        onChange={(event) => onChange(Number(event.target.value))}
        className="border border-slate-300 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 max-w-md"
      >
        <option value={-1}>{emptyLabel}</option>

        {candidates.map((column) => (
          <option key={column.column} value={column.column}>
            {excelColumn(column.column)} ·{' '}
            {columnName(headers, column.column)}
            {column.matched > 0
              ? ` — ${column.matched} del catálogo (${Math.round(column.score * 100)}%)`
              : ''}
          </option>
        ))}
      </select>

      <span className="text-xs text-slate-500">{hint}</span>

      {manual && (
        <button
          onClick={() => onChange(null)}
          className="text-xs font-medium text-blue-700 hover:underline"
        >
          Volver a detectarla
        </button>
      )}
    </div>
  )
}

interface FileCardProps {
  file: LoadedFile
  onRemove: () => void
}

/** Un archivo cargado: cuánto trae y cómo le fue */
function FileCard({ file, onRemove }: FileCardProps) {
  if (file.error) {
    return (
      <div className="flex items-start justify-between gap-4 rounded-lg border border-red-200 bg-red-50 px-4 py-3">
        <p className="text-sm text-red-700">
          <span className="font-medium">{file.name}</span>: {file.error}
        </p>

        <button
          onClick={onRemove}
          className="text-xs text-red-400 hover:text-red-700 shrink-0"
        >
          ✕
        </button>
      </div>
    )
  }

  return (
    <div className="flex items-center gap-3 rounded-lg border border-slate-200 px-4 py-2.5">
      <span className="text-sm font-medium text-slate-800 truncate">
        {file.name}
      </span>

      <span className="text-xs text-slate-500 shrink-0">
        {file.data.rows.length.toLocaleString('es-CO')} filas ·{' '}
        {file.data.headers.length} columnas · hoja «{file.data.sheetName}»
      </span>

      <button
        onClick={onRemove}
        className="ml-auto text-xs text-slate-400 hover:text-red-600 shrink-0"
        title="Quitar"
      >
        ✕
      </button>
    </div>
  )
}

export default Tipificaciones
