import { useCallback, useEffect, useRef, useState } from 'react'

import BuzonPanel from './BuzonPanel'
import RpaFilePicker from './RpaFilePicker'
import { useActivosOt } from '../hooks/useActivosOt'
import { useBasePlana } from '../hooks/useBasePlana'
import { useBuzon } from '../hooks/useBuzon'
import { useRpaExcel } from '../hooks/useRpaExcel'
import type { RpaSource } from '../hooks/useRpaExcel'
import { useRpaTemplate } from '../hooks/useRpaTemplate'
import { buzonSource } from '../services/buzon'
import type { BuzonRpa } from '../services/buzon'
import type { SplitMode } from '../services/rpaExcel'
import type { ExportFormat } from '../hooks/useFileActions'

type Mode = 'dividir' | 'unir'

interface RpaExcelProps {
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>
  uploadSibling: (itemId: string, name: string, blob: Blob) => Promise<unknown>
  darkMode: boolean
}

/**
 * Las carpetas de SharePoint de las que sale una base para repartir.
 *
 * Son dos: la de bases planas y el consolidado de Activos OT. Las dos se
 * montan aquí para que las dos pestañas del selector tengan qué mostrar.
 */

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
 * «Base Plana» de SharePoint, del equipo o del buzón de los robots.
 *
 * Y aquí se cierra el circuito completo, que antes eran dos programas:
 *
 *     base plana  →  dividir  →  AuRPA_Buzon/RPAn/entrada  →  el robot
 *                                                              ↓
 *     Base Plana  ←   unir    ←  AuRPA_Buzon/RPAn/salida   ←────┘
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

  /**
   * Repartir las partes al buzón, que es lo que se quiere casi siempre: es el
   * paso que antes se hacía a mano, copiando cada archivo a su carpeta.
   */
  const [toBuzon, setToBuzon] = useState(true)

  /** Bajar además el .zip. Con el reparto puesto suele sobrar */
  const [downloadZip, setDownloadZip] = useState(false)

  /** Registros del archivo elegido, para saber cómo repartirlos */
  const [total, setTotal] = useState<number | null>(null)

  const basePlana = useBasePlana()
  const activosOt = useActivosOt()
  const buzon = useBuzon()
  const plantilla = useRpaTemplate()

  /** Para elegir otro Excel como plantilla */
  const templateInput = useRef<HTMLInputElement>(null)

  /**
   * Tras subir algo se releen las dos carpetas sin caché, para que aparezca ya.
   *
   * Se releen las dos y no solo la de origen porque lo subido va junto al
   * archivo del que salió, y desde aquí no se sabe de cuál de las dos era: la
   * caché de la API absorbe la lectura de más.
   */
  const refreshBasePlana = useCallback(() => {
    void basePlana.refresh(true)
    void activosOt.refresh(true)
  }, [basePlana, activosOt])

  /** Lo repartido tiene que verse en el tablero sin esperar al sondeo */
  const refreshBuzon = useCallback(() => {
    void buzon.refresh()
  }, [buzon])

  const rpa = useRpaExcel(
    fetchFileBuffer,
    uploadSibling,
    refreshBasePlana,
    refreshBuzon,
  )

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

    void rpa.split(target, {
      mode: split,
      value,
      format,
      upload,
      template,
      buzon: toBuzon,
      // Sin reparto y sin .zip no quedaría nada: ahí el .zip va igual
      download: downloadZip || !toBuzon,
    })
  }

  /** Toma lo que un robot devolvió y lo deja listo para unir */
  const useSalida = (robot: BuzonRpa) => {
    const incoming = robot.stages.salida.map((file) =>
      buzonSource(robot.id, 'salida', file),
    )

    setMode('unir')
    rpa.reset()
    setTotal(null)
    setSources((previous) => {
      // Lo que estuviera elegido para dividir no tiene nada que ver con esto:
      // solo se conserva si ya se venía armando una unión
      const anterior = mode === 'unir' ? previous : []
      const keys = new Set(anterior.map((source) => source.key))

      return [
        ...anterior,
        ...incoming.filter((source) => !keys.has(source.key)),
      ]
    })
  }

  const radio = (checked: boolean) =>
    `w-4 h-4 shrink-0 rounded-full border flex items-center justify-center ${
      checked ? 'border-blue-700 border-[5px]' : 'border-slate-300 dark:border-slate-700'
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
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl p-2 flex gap-2">
        {(['dividir', 'unir'] as const).map((value) => (
          <button
            key={value}
            onClick={() => changeMode(value)}
            disabled={rpa.busy}
            className={`flex-1 px-4 py-3 rounded-lg text-sm font-medium transition-colors disabled:opacity-50 ${
              mode === value
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800/60'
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
        activosOt={activosOt}
        buzon={buzon}
        disabled={rpa.busy}
      />

      {/* Cuántos registros tiene lo que se va a dividir */}
      {mode === 'dividir' && total !== null && (
        <p className="text-sm font-medium text-blue-700 dark:text-blue-300">
          📄 El archivo tiene {total.toLocaleString('es-CO')} registros.
        </p>
      )}

      {/* Cómo se reparten los registros */}
      {mode === 'dividir' && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
            <h2 className="font-semibold text-slate-800 dark:text-slate-100">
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

              <span className="text-sm text-slate-700 dark:text-slate-200">En partes iguales:</span>

              <input
                type="number"
                min="1"
                value={parts}
                disabled={split !== 'iguales'}
                onChange={(event) => setParts(Number(event.target.value))}
                className="w-20 border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500 dark:text-slate-400">RPA</span>
            </label>

            <label className="flex items-center gap-3 cursor-pointer">
              <span className={radio(split === 'fijo')} />

              <input
                type="radio"
                className="sr-only"
                checked={split === 'fijo'}
                onChange={() => setSplit('fijo')}
              />

              <span className="text-sm text-slate-700 dark:text-slate-200">Registros por RPA:</span>

              <input
                type="number"
                min="1"
                value={perPart}
                disabled={split !== 'fijo'}
                onChange={(event) => setPerPart(Number(event.target.value))}
                className="w-24 border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500 dark:text-slate-400">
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

              <span className="text-sm text-slate-700 dark:text-slate-200">Personalizado:</span>

              <input
                value={custom}
                placeholder="300, 100, 50"
                disabled={split !== 'personalizado'}
                onChange={(event) => setCustom(event.target.value)}
                className="w-40 border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 disabled:bg-slate-100 disabled:text-slate-400"
              />

              <span className="text-sm text-slate-500 dark:text-slate-400">
                el resto va a un RPA extra
              </span>
            </label>

            {/* Cómo queda el reparto pedido, antes de generarlo */}
            {split === 'personalizado' &&
              total !== null &&
              customSizes.length > 0 && (
                <p className="text-xs text-slate-500 dark:text-slate-400">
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
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
          <h2 className="font-semibold text-slate-800 dark:text-slate-100">
            Plantilla (formato base)
          </h2>

          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
            Las columnas con las que sale el resultado. Las bases planas traen
            cuatro; el robot necesita las de la plantilla —«RPA», «Estado»,
            «Numero cliente»…— para poder ir llenándolas.
          </p>
        </div>

        <div className="p-5 space-y-3">
          <div className="flex flex-wrap items-center gap-3">
            <span className="text-sm text-slate-700 dark:text-slate-200">
              {plantilla.loading
                ? 'Leyendo la plantilla…'
                : plantilla.template
                  ? plantilla.template.name
                  : 'Sin plantilla: cada archivo sale con sus propias columnas.'}
            </span>

            {plantilla.template && (
              <span className="text-xs font-medium text-blue-700 dark:text-blue-300 bg-blue-50 dark:bg-blue-950/40 border border-blue-200 dark:border-blue-900/60 rounded px-2 py-0.5">
                {plantilla.template.headers.length} columnas
                {plantilla.template.rpaColumn < 0 ? ' · sin columna RPA' : ''}
              </span>
            )}

            <div className="ml-auto flex items-center gap-2">
              <button
                onClick={() => templateInput.current?.click()}
                disabled={rpa.busy}
                className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60 disabled:opacity-50"
              >
                Elegir otra…
              </button>

              <button
                onClick={() => void plantilla.loadDefault()}
                disabled={rpa.busy || plantilla.loading}
                className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60 disabled:opacity-50"
              >
                Usar la de RPA Excel
              </button>

              <button
                onClick={plantilla.clear}
                disabled={rpa.busy || !plantilla.template}
                className="px-3 py-1.5 text-sm font-medium rounded-lg text-slate-500 dark:text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
              >
                Sin plantilla
              </button>
            </div>
          </div>

          {plantilla.error && (
            <p className="text-sm text-red-700 dark:text-red-300 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900/60 rounded-lg px-3 py-2">
              {plantilla.error}
            </p>
          )}

          {plantilla.template && (
            <p className="text-xs text-slate-500 dark:text-slate-400 truncate">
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
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl p-5 space-y-4">
        <div>
          <p className="text-sm font-medium text-slate-700 dark:text-slate-200 mb-2">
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
                    : 'border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                }`}
              >
                {value === 'xlsx' ? 'Excel (.xlsx)' : 'CSV UTF-8'}
              </button>
            ))}
          </div>
        </div>

        {mode === 'dividir' && (
          <label className="flex items-start gap-3 cursor-pointer">
            <input
              type="checkbox"
              checked={toBuzon}
              disabled={rpa.busy}
              onChange={(event) => setToBuzon(event.target.checked)}
              className="mt-0.5 w-4 h-4 accent-blue-700"
            />

            <span className="text-sm text-slate-700 dark:text-slate-200">
              Repartir las partes al buzón de los robots
              <span className="block text-xs text-slate-500 dark:text-slate-400">
                Cada parte entra por la carpeta «entrada» del robot que le toca:
                el _RPA1 a RPA1, el _RPA2 a RPA2, y así. El robot que no exista
                se crea. Si ya hay un archivo con ese nombre esperando, no se
                reemplaza.
              </span>
            </span>
          </label>
        )}

        {mode === 'dividir' && (
          <label
            className={`flex items-start gap-3 ${
              toBuzon ? 'cursor-pointer' : 'opacity-50'
            }`}
          >
            <input
              type="checkbox"
              checked={downloadZip || !toBuzon}
              disabled={!toBuzon || rpa.busy}
              onChange={(event) => setDownloadZip(event.target.checked)}
              className="mt-0.5 w-4 h-4 accent-blue-700"
            />

            <span className="text-sm text-slate-700 dark:text-slate-200">
              Bajar también el .zip con las partes
              <span className="block text-xs text-slate-500 dark:text-slate-400">
                {toBuzon
                  ? 'Repartiendo al buzón no hace falta, pero sirve para tener ' +
                    'una copia a mano.'
                  : 'Sin reparto al buzón el .zip es la única salida, así que ' +
                    'va siempre.'}
              </span>
            </span>
          </label>
        )}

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

          <span className="text-sm text-slate-700 dark:text-slate-200">
            Subir el resultado a SharePoint
            <span className="block text-xs text-slate-500 dark:text-slate-400">
              {fromSharePoint
                ? 'Queda en la misma carpeta Base Plana, junto al archivo original. Si ya existe uno con ese nombre, no se reemplaza.'
                : 'Solo aplica a los archivos que salen de SharePoint: los del equipo no tienen carpeta a la que volver.'}
            </span>
          </span>
        </label>

        <p className="text-xs text-slate-500 dark:text-slate-400">
          {mode === 'dividir'
            ? 'Las partes salen con el nombre de la base y _RPA1, _RPA2, y así. La columna «RPA» de la plantilla queda marcada con RPA1, RPA2… en cada parte, que es el mismo robot al que se le entrega.'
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
            ? toBuzon
              ? '✂  Dividir y repartir a los robots'
              : '✂  Dividir archivo'
            : `🔗  Unir ${sources.length || ''} archivo${sources.length === 1 ? '' : 's'}`}
      </button>

      {/* Avance */}
      {rpa.progress !== null && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl px-5 py-4 flex items-center gap-4">
          <span className="text-sm font-medium text-slate-600 dark:text-slate-300">Progreso</span>

          <div className="flex-1 h-3 bg-slate-200 dark:bg-slate-700 rounded-full overflow-hidden">
            <div
              className="h-full bg-blue-700 transition-all duration-300"
              style={{ width: `${rpa.progress}%` }}
            />
          </div>

          <span className="text-sm font-semibold text-blue-700 dark:text-blue-300 w-12 text-right">
            {rpa.progress}%
          </span>
        </div>
      )}

      {/* Cómo terminó */}
      {rpa.error && (
        <div className="flex items-start justify-between gap-4 rounded-xl border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-5 py-3">
          <p className="text-sm text-red-700 dark:text-red-300">{rpa.error}</p>

          <button
            onClick={rpa.reset}
            className="text-sm font-medium text-red-700 dark:text-red-300 hover:underline shrink-0"
          >
            Cerrar
          </button>
        </div>
      )}

      {rpa.result && (
        <div
          className={`flex items-start justify-between gap-4 rounded-xl border px-5 py-3 ${
            rpa.result.fallidos.length || rpa.result.buzon.fallidos.length
              ? 'border-amber-200 dark:border-amber-900/60 bg-amber-50 dark:bg-amber-950/40'
              : 'border-green-200 dark:border-green-900/60 bg-green-50 dark:bg-green-950/40'
          }`}
        >
          <div
            className={`text-sm ${
              rpa.result.fallidos.length || rpa.result.buzon.fallidos.length
                ? 'text-amber-800 dark:text-amber-200'
                : 'text-green-800 dark:text-green-200'
            }`}
          >
            <p>
              {mode === 'dividir'
                ? `Se generaron ${rpa.result.generados.length} archivo(s).`
                : `El archivo unido quedó con ${rpa.result.generados[0]?.rows.toLocaleString('es-CO')} registros.`}

              {rpa.result.buzon.intento &&
                ` ${rpa.result.buzon.entregados.length} de ${
                  rpa.result.buzon.entregados.length +
                  rpa.result.buzon.fallidos.length
                } quedaron en el buzón${
                  rpa.result.buzon.entregados.length
                    ? ` (${rpa.result.buzon.entregados
                        .map((entrega) => entrega.rpa)
                        .join(', ')})`
                    : ''
                }.`}

              {rpa.result.intentoSubida &&
                ` ${rpa.result.subidos} de ${
                  rpa.result.subidos + rpa.result.fallidos.length
                } quedaron en SharePoint.`}
            </p>

            {rpa.result.buzon.fallidos.length > 0 && (
              <ul className="mt-2 space-y-1">
                {rpa.result.buzon.fallidos.map((fallido) => (
                  <li key={`${fallido.rpa}:${fallido.name}`}>
                    <span className="font-medium">
                      {fallido.rpa} · {fallido.name}
                    </span>
                    {': '}
                    {fallido.motivo}
                  </li>
                ))}
              </ul>
            )}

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
              rpa.result.fallidos.length || rpa.result.buzon.fallidos.length
                ? 'text-amber-800 dark:text-amber-200'
                : 'text-green-800 dark:text-green-200'
            }`}
          >
            Cerrar
          </button>
        </div>
      )}

      {/* Cómo va el buzón: qué tiene cada robot en la mano */}
      <BuzonPanel buzon={buzon} onUseSalida={useSalida} />

      {/* Detalle del proceso */}
      {rpa.log.length > 0 && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-3 border-b border-slate-200 dark:border-slate-800">
            <h2 className="font-semibold text-slate-800 dark:text-slate-100 text-sm">Detalle</h2>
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
