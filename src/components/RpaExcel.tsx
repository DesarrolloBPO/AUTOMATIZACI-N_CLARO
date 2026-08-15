import { useCallback, useEffect, useRef, useState } from 'react'

import RpaFilePicker from './RpaFilePicker'
import { useBasePlana } from '../hooks/useBasePlana'
import { useRpaExcel } from '../hooks/useRpaExcel'
import type { RpaSource } from '../hooks/useRpaExcel'
import { useRpaTemplate } from '../hooks/useRpaTemplate'
import type { SplitMode } from '../services/rpaExcel'
import type { ExportFormat } from '../hooks/useFileActions'

type Mode = 'dividir' | 'unir'

interface RpaExcelProps {
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>
  uploadSibling: (itemId: string, name: string, blob: Blob) => Promise<unknown>
  darkMode: boolean
}

/** Lee «300, 100, 50» o «300; 100; 50» como lista de tamaños */
function parseCustomSizes(text: string) {
  return text
    .replace(/;/g, ',')
    .split(',')
    .map((part) => part.trim())
    .filter(Boolean)
    .map(Number)
}

/**
 * RPA Excel dentro de la aplicación: divide una base en RPA1, RPA2… y vuelve a
 * unir las partes cuando los robots terminan.
 *
 * Es el mismo proceso de la app de escritorio, pero sin instalar nada: los
 * archivos se leen y se escriben en el navegador, y pueden venir de la carpeta
 * «Base Plana» de SharePoint o del equipo.
 */
function RpaExcel({ fetchFileBuffer, uploadSibling, darkMode }: RpaExcelProps) {
  const [mode, setMode] = useState<Mode>('dividir')
  const [sources, setSources] = useState<RpaSource[]>([])

  const [split, setSplit] = useState<SplitMode>('iguales')
  const [parts, setParts] = useState(2)
  const [perPart, setPerPart] = useState(100)
  const [custom, setCustom] = useState('')

  const [format, setFormat] = useState<ExportFormat>('xlsx')
  const [upload, setUpload] = useState(false)

  /** Registros del archivo elegido, para saber cómo repartirlos */
  const [total, setTotal] = useState<number | null>(null)

  const basePlana = useBasePlana()
  const plantilla = useRpaTemplate()

  /** Para elegir otro Excel como plantilla */
  const templateInput = useRef<HTMLInputElement>(null)

  /** Tras subir algo se relee la carpeta sin caché, para que aparezca ya */
  const refreshBasePlana = useCallback(() => {
    void basePlana.refresh(true)
  }, [basePlana])

  const rpa = useRpaExcel(fetchFileBuffer, uploadSibling, refreshBasePlana)

  const target = sources[0] ?? null
  const fromSharePoint = sources.some((source) => source.itemId)

  // Cuántos registros trae el archivo que se va a dividir. Se lee al elegirlo
  // porque es lo que decide si el reparto pedido cabe.
  useEffect(() => {
    if (mode !== 'dividir' || !target) {
      setTotal(null)
      return
    }

    let cancelled = false

    rpa
      .countRows(target)
      .then((rows) => {
        if (!cancelled) setTotal(rows)
      })
      .catch(() => {
        if (!cancelled) setTotal(null)
      })

    return () => {
      cancelled = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [mode, target?.key])

  const changeMode = (value: Mode) => {
    setMode(value)
    setSources([])
    setTotal(null)
    rpa.reset()
  }

  const customSizes = parseCustomSizes(custom)

  const canRun =
    !rpa.busy &&
    sources.length > 0 &&
    (mode === 'unir' ||
      (split === 'iguales' && parts >= 1) ||
      (split === 'fijo' && perPart >= 1) ||
      (split === 'personalizado' &&
        customSizes.length > 0 &&
        customSizes.every((size) => Number.isInteger(size) && size > 0)))

  const run = () => {
    const template = plantilla.template

    if (mode === 'unir') {
      void rpa.merge(sources, { format, upload, template })
      return
    }

    if (!target) return

    const value =
      split === 'iguales'
        ? parts
        : split === 'fijo'
          ? perPart
          : customSizes

    void rpa.split(target, { mode: split, value, format, upload, template })
  }

  const radio = (checked: boolean) =>
    `w-4 h-4 shrink-0 rounded-full border flex items-center justify-center ${
      checked ? 'border-blue-700 border-[5px]' : 'border-slate-300'
    }`

  return (
    <div className="space-y-6">

      {/* Título */}
      <div>
        <h1
          className={`text-2xl font-bold transition-colors ${
            darkMode ? 'text-white' : 'text-slate-900'
          }`}
        >
          RPA Excel
        </h1>

        <p
          className={`mt-1 transition-colors ${
            darkMode ? 'text-slate-400' : 'text-slate-500'
          }`}
        >
          Divide una base en RPA1, RPA2… y vuelve a unir las partes cuando los
          robots terminan.
        </p>
      </div>

      {/* Qué se va a hacer */}
      <div className="bg-white border border-slate-200 rounded-xl p-2 flex gap-2">
        {(['dividir', 'unir'] as const).map((value) => (
          <button
            key={value}
            onClick={() => changeMode(value)}
            disabled={rpa.busy}
            className={`flex-1 px-4 py-3 rounded-lg text-sm font-medium transition-colors disabled:opacity-50 ${
              mode === value
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 hover:bg-slate-50'
            }`}
          >
            {value === 'dividir' ? '✂  Dividir un archivo' : '🔗  Unir archivos'}
          </button>
        ))}
      </div>

      <RpaFilePicker
        multiple={mode === 'unir'}
        selected={sources}
        onChange={setSources}
        basePlana={basePlana}
        disabled={rpa.busy}
      />

      {/* Cuántos registros tiene lo que se va a dividir */}
      {mode === 'dividir' && total !== null && (
        <p className="text-sm font-medium text-blue-700">
          📄 El archivo tiene {total.toLocaleString('es-CO')} registros.
        </p>
      )}

      {/* Cómo se reparten los registros */}
      {mode === 'dividir' && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200">
            <h2 className="font-semibold text-slate-800">
              ¿Cómo repartir los registros?
            </h2>
          </div>

          <div className="p-5 space-y-4">

            <label className="flex items-center gap-3 cursor-pointer">
              <span className={radio(split === 'iguales')} />

              <input
                type="radio"
                className="sr-only"
                checked={split === 'iguales'}
                onChange={() => setSplit('iguales')}
              />

              <span className="text-sm text-slate-700">En partes iguales:</span>

              <input
                type="number"
                min="1"
                value={parts}
                disabled={split !== 'iguales'}
                onChange={(event) => setParts(Number(event.target.value))}
                className="w-20 border border-slate-300 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500">RPA</span>
            </label>

            <label className="flex items-center gap-3 cursor-pointer">
              <span className={radio(split === 'fijo')} />

              <input
                type="radio"
                className="sr-only"
                checked={split === 'fijo'}
                onChange={() => setSplit('fijo')}
              />

              <span className="text-sm text-slate-700">Registros por RPA:</span>

              <input
                type="number"
                min="1"
                value={perPart}
                disabled={split !== 'fijo'}
                onChange={(event) => setPerPart(Number(event.target.value))}
                className="w-24 border border-slate-300 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500">
                c/u (se crean los que hagan falta)
              </span>
            </label>

            <label className="flex items-center gap-3 cursor-pointer">
              <span className={radio(split === 'personalizado')} />

              <input
                type="radio"
                className="sr-only"
                checked={split === 'personalizado'}
                onChange={() => setSplit('personalizado')}
              />

              <span className="text-sm text-slate-700">Personalizado:</span>

              <input
                value={custom}
                placeholder="300, 100, 50"
                disabled={split !== 'personalizado'}
                onChange={(event) => setCustom(event.target.value)}
                className="w-40 border border-slate-300 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500">
                el resto va a un RPA extra
              </span>
            </label>

            {/* Cómo queda el reparto pedido, antes de generarlo */}
            {split === 'personalizado' &&
              total !== null &&
              customSizes.length > 0 && (
                <p className="text-xs text-slate-500">
                  {customSizes.reduce((sum, size) => sum + size, 0) > total
                    ? `Los tamaños suman más que los ${total.toLocaleString('es-CO')} registros del archivo.`
                    : `Quedan ${customSizes.length} RPA` +
                      (customSizes.reduce((sum, size) => sum + size, 0) < total
                        ? `, más uno con los ${(
                            total - customSizes.reduce((sum, size) => sum + size, 0)
                          ).toLocaleString('es-CO')} registros que sobran.`
                        : '.')}
                </p>
              )}

          </div>
        </div>
      )}

      {/* Plantilla: las columnas con las que sale el resultado */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200">
          <h2 className="font-semibold text-slate-800">
            Plantilla (formato base)
          </h2>

          <p className="text-sm text-slate-500 mt-1">
            Las columnas con las que sale el resultado. Las bases planas traen
            cuatro; el robot necesita las de la plantilla —«RPA», «Estado»,
            «Numero cliente»…— para poder ir llenándolas.
          </p>
        </div>

        <div className="p-5 space-y-3">
          <div className="flex flex-wrap items-center gap-3">
            <span className="text-sm text-slate-700">
              {plantilla.loading
                ? 'Leyendo la plantilla…'
                : plantilla.template
                  ? plantilla.template.name
                  : 'Sin plantilla: cada archivo sale con sus propias columnas.'}
            </span>

            {plantilla.template && (
              <span className="text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded px-2 py-0.5">
                {plantilla.template.headers.length} columnas
                {plantilla.template.rpaColumn < 0 ? ' · sin columna RPA' : ''}
              </span>
            )}

            <div className="ml-auto flex items-center gap-2">
              <button
                onClick={() => templateInput.current?.click()}
                disabled={rpa.busy}
                className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50 disabled:opacity-50"
              >
                Elegir otra…
              </button>

              <button
                onClick={() => void plantilla.loadDefault()}
                disabled={rpa.busy || plantilla.loading}
                className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 hover:bg-slate-50 disabled:opacity-50"
              >
                Usar la de RPA Excel
              </button>

              <button
                onClick={plantilla.clear}
                disabled={rpa.busy || !plantilla.template}
                className="px-3 py-1.5 text-sm font-medium rounded-lg text-slate-500 hover:bg-slate-100 disabled:opacity-50"
              >
                Sin plantilla
              </button>
            </div>
          </div>

          {plantilla.error && (
            <p className="text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
              {plantilla.error}
            </p>
          )}

          {plantilla.template && (
            <p className="text-xs text-slate-500 truncate">
              {plantilla.template.headers
                .map((header) => (header == null ? '—' : String(header)))
                .join(' · ')}
            </p>
          )}

          <input
            ref={templateInput}
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0]

              if (file) void plantilla.loadFile(file)

              // Que volver a elegir el mismo archivo dispare el cambio
              event.target.value = ''
            }}
          />
        </div>
      </div>

      {/* Formato y destino */}
      <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
        <div>
          <p className="text-sm font-medium text-slate-700 mb-2">
            Formato de salida
          </p>

          <div className="flex gap-2 max-w-sm">
            {(['xlsx', 'csv'] as const).map((value) => (
              <button
                key={value}
                onClick={() => setFormat(value)}
                className={`flex-1 px-3 py-2 rounded-lg border text-sm font-medium transition-colors ${
                  format === value
                    ? 'bg-blue-700 border-blue-700 text-white'
                    : 'border-slate-300 text-slate-700 hover:bg-slate-50'
                }`}
              >
                {value === 'xlsx' ? 'Excel (.xlsx)' : 'CSV UTF-8'}
              </button>
            ))}
          </div>
        </div>

        <label
          className={`flex items-start gap-3 ${
            fromSharePoint ? 'cursor-pointer' : 'opacity-50'
          }`}
        >
          <input
            type="checkbox"
            checked={upload && fromSharePoint}
            disabled={!fromSharePoint || rpa.busy}
            onChange={(event) => setUpload(event.target.checked)}
            className="mt-0.5 w-4 h-4 accent-blue-700"
          />

          <span className="text-sm text-slate-700">
            Subir el resultado a SharePoint
            <span className="block text-xs text-slate-500">
              {fromSharePoint
                ? 'Queda en la misma carpeta Base Plana, junto al archivo original. Si ya existe uno con ese nombre, no se reemplaza.'
                : 'Solo aplica a los archivos que salen de SharePoint: los del equipo no tienen carpeta a la que volver.'}
            </span>
          </span>
        </label>

        <p className="text-xs text-slate-500">
          {mode === 'dividir'
            ? 'Las partes bajan juntas en un .zip, con el nombre de la base y _RPA1, _RPA2, y así. La columna «RPA» de la plantilla queda marcada con RPA1, RPA2… en cada parte.'
            : 'El archivo unido baja con el nombre de la base original, sin el _RPAn. Las columnas de los archivos se emparejan por su encabezado.'}
        </p>
      </div>

      {/* Ejecutar */}
      <button
        onClick={run}
        disabled={!canRun}
        className="w-full px-4 py-3 rounded-xl bg-blue-700 text-white font-semibold hover:bg-blue-800 disabled:opacity-50 transition-colors"
      >
        {rpa.busy
          ? 'Procesando…'
          : mode === 'dividir'
            ? '✂  Dividir archivo'
            : `🔗  Unir ${sources.length || ''} archivo${sources.length === 1 ? '' : 's'}`}
      </button>

      {/* Avance */}
      {rpa.progress !== null && (
        <div className="bg-white border border-slate-200 rounded-xl px-5 py-4 flex items-center gap-4">
          <span className="text-sm font-medium text-slate-600">Progreso</span>

          <div className="flex-1 h-3 bg-slate-200 rounded-full overflow-hidden">
            <div
              className="h-full bg-blue-700 transition-all duration-300"
              style={{ width: `${rpa.progress}%` }}
            />
          </div>

          <span className="text-sm font-semibold text-blue-700 w-12 text-right">
            {rpa.progress}%
          </span>
        </div>
      )}

      {/* Cómo terminó */}
      {rpa.error && (
        <div className="flex items-start justify-between gap-4 rounded-xl border border-red-200 bg-red-50 px-5 py-3">
          <p className="text-sm text-red-700">{rpa.error}</p>

          <button
            onClick={rpa.reset}
            className="text-sm font-medium text-red-700 hover:underline shrink-0"
          >
            Cerrar
          </button>
        </div>
      )}

      {rpa.result && (
        <div
          className={`flex items-start justify-between gap-4 rounded-xl border px-5 py-3 ${
            rpa.result.fallidos.length
              ? 'border-amber-200 bg-amber-50'
              : 'border-green-200 bg-green-50'
          }`}
        >
          <div
            className={`text-sm ${
              rpa.result.fallidos.length ? 'text-amber-800' : 'text-green-800'
            }`}
          >
            <p>
              {mode === 'dividir'
                ? `Se generaron ${rpa.result.generados.length} archivo(s) y bajaron en un .zip.`
                : `El archivo unido quedó con ${rpa.result.generados[0]?.rows.toLocaleString('es-CO')} registros.`}

              {rpa.result.intentoSubida &&
                ` ${rpa.result.subidos} de ${
                  rpa.result.subidos + rpa.result.fallidos.length
                } quedaron en SharePoint.`}
            </p>

            {rpa.result.fallidos.length > 0 && (
              <ul className="mt-2 space-y-1">
                {rpa.result.fallidos.map((fallido) => (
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
            onClick={rpa.reset}
            className={`text-sm font-medium hover:underline shrink-0 ${
              rpa.result.fallidos.length ? 'text-amber-800' : 'text-green-800'
            }`}
          >
            Cerrar
          </button>
        </div>
      )}

      {/* Detalle del proceso */}
      {rpa.log.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-3 border-b border-slate-200">
            <h2 className="font-semibold text-slate-800 text-sm">Detalle</h2>
          </div>

          <pre className="max-h-64 overflow-y-auto bg-slate-900 text-slate-200 text-xs font-mono px-5 py-4 whitespace-pre-wrap">
            {rpa.log.join('\n')}
          </pre>
        </div>
      )}

    </div>
  )
}

export default RpaExcel
