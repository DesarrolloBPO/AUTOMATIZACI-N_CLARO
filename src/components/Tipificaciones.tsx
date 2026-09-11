import { useEffect, useMemo, useRef, useState } from 'react'

import OcmLoadPicker from './OcmLoadPicker'
import { useOcmLoads } from '../hooks/useOcmLoads'
import { useTipificaciones } from '../hooks/useTipificaciones'
import type { LoadedFile } from '../hooks/useTipificaciones'
import { CHANNELS, columnName, excelColumn } from '../services/tipificaciones'
import type { ColumnMatch } from '../services/tipificaciones'
import { buildReportWorkbook } from '../services/tipificacionesReport'
import { safeFileName, saveBlob } from '../services/download'
import {
  addCorte,
  CORTES_POR_DIA,
  detectChannel,
  readCortes,
  removeCorte,
  suggestName,
} from '../services/tipificacionesName'

interface TipificacionesProps {
  darkMode: boolean
}

const ACCEPT = '.xlsx,.xls,.csv,.txt'

/** De dónde se sacan los archivos de gestión */
type Origin = 'ocm' | 'local'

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
  const ocm = useOcmLoads()

  const [origin, setOrigin] = useState<Origin>('ocm')
  const [dragging, setDragging] = useState(false)
  const inputRef = useRef<HTMLInputElement>(null)

  /** Escrito a mano; con null vale el nombre que se propone solo */
  const [name, setName] = useState<string | null>(null)
  const [saving, setSaving] = useState(false)
  const [saveError, setSaveError] = useState<string | null>(null)

  /** Cuántas descargas van de cada corte, guardado en el navegador */
  const [cortes, setCortes] = useState(readCortes)

  const report = tip.report

  /**
   * El nombre que se propone: canal, grupo, fecha de la base y el lote que va.
   *
   * Sale de lo que está cargado, así que cambia solo al agregar o quitar
   * archivos. Lo que se escriba a mano manda sobre esto.
   */
  const sugerido = useMemo(
    // El canal a secas: el grupo lo pone el propio nombre, así que pasar
    // «Blaster Recu» dejaría un «Blaster Recu Recu»
    () => suggestName(tip.readable, cortes, tip.rules.canal),
    [tip.readable, cortes, tip.rules.canal],
  )

  const nombreFinal = name ?? sugerido?.name ?? defaultName()

  /** El canal que dice el nombre de la base; null si el nombre no lo dice */
  const canalDetectado = tip.readable[0]
    ? detectChannel(tip.readable[0].name, tip.readable[0].campaign)
    : null

  /** Cambia al agregar o quitar archivos, y solo entonces */
  const cargados = tip.readable.map((file) => file.key).join('|')

  const canalAplicado = useRef<string | null>(null)

  // Sueltos, para que el efecto no dependa del objeto entero del hook
  const canalActual = tip.rules.id
  const { setChannel } = tip

  /**
   * Pone el canal que le toca a lo que se cargó.
   *
   * Una base de Blaster se compara con las reglas de Blaster y una de Voice con
   * las de Voice; elegirlo a mano era un paso más y un error posible. Solo se
   * hace al cambiar los archivos: si después alguien mueve el selector, manda
   * lo que eligió.
   */
  useEffect(() => {
    if (!canalDetectado || canalAplicado.current === cargados) return

    canalAplicado.current = cargados

    if (canalDetectado !== canalActual) setChannel(canalDetectado)
  }, [canalDetectado, cargados, canalActual, setChannel])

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
        `${safeFileName(nombreFinal.trim() || defaultName())}.xlsx`,
      )

      // El corte queda entregado: el siguiente documento propone el lote
      // siguiente. Si la descarga fue una prueba y el archivo se borra, está
      // el «Deshacer» de al lado para volver atrás
      if (sugerido) setCortes((previous) => addCorte(previous, sugerido.key))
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
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl p-2 flex gap-2">
        {CHANNELS.map((channel) => (
          <button
            key={channel.id}
            onClick={() => tip.setChannel(channel.id)}
            className={`flex-1 px-4 py-3 rounded-lg text-sm font-medium transition-colors ${
              tip.rules.id === channel.id
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800/60'
            }`}
          >
            {channel.label}
          </button>
        ))}
      </div>

      <p className="text-sm text-slate-500 dark:text-slate-400 -mt-3">
        {canalDetectado === tip.rules.id && tip.readable[0] && (
          <span className="font-medium text-slate-600 dark:text-slate-300">
            Elegido por el nombre de la base ({tip.readable[0].name}).{' '}
          </span>
        )}

        {tip.rules.hint}
      </p>

      {/* Catálogo */}
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl px-5 py-4">
        <div className="flex flex-wrap items-center gap-3">
          <h2 className="font-semibold text-slate-800 dark:text-slate-100">Catálogo</h2>

          {tip.loadingCatalog ? (
            <span className="text-sm text-slate-500 dark:text-slate-400">Leyendo…</span>
          ) : (
            <span className="text-xs font-medium text-blue-700 dark:text-blue-300 bg-blue-50 dark:bg-blue-950/40 border border-blue-200 dark:border-blue-900/60 rounded px-2 py-0.5">
              {tip.catalog.length} tipificaciones
            </span>
          )}

          <span className="ml-auto text-xs text-slate-500 dark:text-slate-400">
            Sale de <code>public/tipificaciones/catalogo.xlsx</code>: para
            cambiar la lista se reemplaza ese archivo.
          </span>
        </div>

        {tip.catalogError && (
          <p className="mt-3 text-sm text-red-700 dark:text-red-300 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900/60 rounded-lg px-3 py-2">
            {tip.catalogError}
          </p>
        )}
      </div>

      {/* Archivos */}
      <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-3">
          <div>
            <h2 className="font-semibold text-slate-800 dark:text-slate-100">
              Archivos de gestión
            </h2>

            <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
              Agrega los que hagan falta —de OCM o del equipo—: los lotes de una
              misma base se juntan y cuentan como un solo conjunto de registros.
            </p>
          </div>

          {tip.files.length > 0 && (
            <button
              onClick={tip.clear}
              className="text-sm font-medium text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 shrink-0"
            >
              Limpiar
            </button>
          )}
        </div>

        {/* De dónde salen: del marcador o del equipo. Se pueden mezclar */}
        <div className="flex items-center gap-1 px-5 border-b border-slate-200 dark:border-slate-800">
          <button
            onClick={() => setOrigin('ocm')}
            className={`px-4 py-2 text-sm font-medium border-b-2 transition-colors ${
              origin === 'ocm'
                ? 'border-blue-700 text-blue-700 dark:text-blue-300'
                : 'border-transparent text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200'
            }`}
          >
            Cargas de OCM
          </button>

          <button
            onClick={() => setOrigin('local')}
            className={`px-4 py-2 text-sm font-medium border-b-2 transition-colors ${
              origin === 'local'
                ? 'border-blue-700 text-blue-700 dark:text-blue-300'
                : 'border-transparent text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200'
            }`}
          >
            Mi equipo
          </button>
        </div>

        <div className="p-5 space-y-4">
          {origin === 'ocm' ? (
            <OcmLoadPicker
              ocm={ocm}
              chosen={tip.ocmChosen}
              onAdd={(loads) => void tip.addFromOcm(loads)}
              busy={tip.busy}
            />
          ) : (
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
                  ? 'border-blue-500 bg-blue-50 dark:bg-blue-950/40'
                  : 'border-slate-300 dark:border-slate-700 hover:border-slate-400 hover:bg-slate-50 dark:hover:bg-slate-800/60'
              }`}
            >
              <p className="text-sm font-medium text-slate-700 dark:text-slate-200">
                {tip.busy ? 'Leyendo los archivos…' : 'Arrastra aquí los Excel'}
              </p>

              <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
                o haz clic para buscarlos · .xlsx, .xls, .csv, .txt
              </p>
            </div>
          )}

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
            <p className="text-sm font-medium text-blue-700 dark:text-blue-300">
              🧾 {tip.readable.length} archivos leídos como uno solo:{' '}
              {report.registros.toLocaleString('es-CO')} registros y{' '}
              {report.sheet.headers.length} columnas.
            </p>
          )}
        </div>
      </div>

      {/* Qué columnas se están usando */}
      {report && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
            <h2 className="font-semibold text-slate-800 dark:text-slate-100">Columnas</h2>

            <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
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

              <span className="text-sm text-slate-700 dark:text-slate-200">
                Solo las tipificaciones en MAYÚSCULAS
                <span className="block text-xs text-slate-500 dark:text-slate-400">
                  Las que traen alguna minúscula, las vacías y las de «(en
                  blanco)» quedan fuera de la dinámica y de las cuentas. Siguen
                  en la hoja de registros.
                  {tip.rules.lowercaseValues.length > 0 &&
                    ` Se salva ${tip.rules.lowercaseValues
                      .map((value) => `«${value}»`)
                      .join(', ')}: viene en minúsculas y aun así cuenta.`}
                  {report.descartadas > 0 &&
                    ` Ahora mismo deja fuera ${report.descartadas.toLocaleString('es-CO')} filas.`}
                </span>
              </span>
            </label>

            {/* Qué valor marca «pasó agente», cuando no es el catálogo */}
            {tip.rules.agentValue !== null && (
              <div className="flex flex-wrap items-center gap-2">
                <label className="text-sm text-slate-700 dark:text-slate-200 w-44 shrink-0">
                  Pasaron agente
                </label>

                <input
                  value={tip.rules.agentValue}
                  onChange={(event) => tip.setAgentValue(event.target.value)}
                  className="border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 w-64"
                />

                <span className="text-xs text-slate-500 dark:text-slate-400">
                  Las filas con ese valor exacto. {report.pasaronAgente.toLocaleString('es-CO')} coinciden.
                </span>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Resultado: el número en pantalla y el documento */}
      {report && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
            <h2 className="font-semibold text-slate-800 dark:text-slate-100">Interesados</h2>

            <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
              {/* Las dos cuentas se explican sueltas: según el canal encajan
                  una dentro de la otra o son grupos aparte */}
              {tip.rules.interesadoSource === 'mayusculas'
                ? 'Los interesados son todas las tipificaciones en MAYÚSCULAS, estén o no en el catálogo. '
                : 'Los interesados son los registros cuya tipificación coincide con el catálogo. '}
              {tip.rules.agentValue === null
                ? 'Pasaron agente todos los que quedaron tipificados, sean del catálogo o no: esa tipificación es el cierre del registro, así que los interesados son siempre una parte de ellos.'
                : `Pasaron agente solo los de «${tip.rules.agentValue}». Esta cuenta y la de interesados son dos grupos aparte: ninguna está dentro de la otra, y no se restan.`}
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
                    ? 'Fuera de la dinámica'
                    : 'Sin tipificar'
                }
                value={
                  report.descartadas > 0
                    ? report.descartadas
                    : report.sinTipificar
                }
              />
            </div>

            <div className="rounded-lg bg-slate-50 dark:bg-[#0f172a] border border-slate-200 dark:border-slate-800 p-4 space-y-3">
              <p className="text-sm text-slate-600 dark:text-slate-300">
                El documento sale con dos hojas:{' '}
                <span className="font-medium">Registros</span>, con todas las
                filas de todos los archivos y las de los interesados en rojo, y{' '}
                <span className="font-medium">Resumen</span>, la dinámica de
                tipificación contra la cuenta de «{report.valueLabel}», con las
                filas de los interesados también en rojo —la tipificación y su
                número—.
              </p>

              <div className="flex flex-wrap items-center gap-2">
                <label className="text-sm text-slate-600 dark:text-slate-300">
                  Nombre del documento:
                </label>

                <input
                  value={nombreFinal}
                  // Al dejarlo vacío vuelve a mandar el nombre que se propone
                  onChange={(event) =>
                    setName(event.target.value.trim() ? event.target.value : null)
                  }
                  className="flex-1 min-w-56 border border-slate-300 dark:border-slate-700 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
                />

                <span className="text-sm text-slate-500 dark:text-slate-400">.xlsx</span>

                <button
                  onClick={() => void download()}
                  disabled={saving}
                  className="px-4 py-2 text-sm font-semibold rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50"
                >
                  {saving ? 'Generando…' : 'Descargar documento'}
                </button>
              </div>

              {sugerido && (
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  {sugerido.downloads === 0
                    ? `Primer corte de ${sugerido.label} de esta base: se propone el Lote 1.`
                    : `Van ${sugerido.downloads} ${
                        sugerido.downloads === 1 ? 'descarga' : 'descargas'
                      } de ${sugerido.label} de esta base${
                        sugerido.downloads >= CORTES_POR_DIA
                          ? ', o sea los tres cortes del día'
                          : ''
                      }.`}

                  {sugerido.downloads > 0 && (
                    <button
                      onClick={() =>
                        setCortes((previous) =>
                          removeCorte(previous, sugerido.key),
                        )
                      }
                      className="ml-2 font-medium text-blue-700 dark:text-blue-300 hover:underline"
                    >
                      Deshacer la última
                    </button>
                  )}

                  {/* Los cortes que se entregaron sin pasar por aquí se suman
                      a mano: si no, el siguiente saldría con un lote repetido */}
                  <button
                    onClick={() =>
                      setCortes((previous) => addCorte(previous, sugerido.key))
                    }
                    className="ml-2 font-medium text-blue-700 dark:text-blue-300 hover:underline"
                    title="Para los cortes de este día que ya entregaste sin usar esta pantalla"
                  >
                    Ya entregué otro
                  </button>

                  {name !== null && (
                    <button
                      onClick={() => setName(null)}
                      className="ml-2 font-medium text-blue-700 dark:text-blue-300 hover:underline"
                    >
                      Usar «{sugerido.name}»
                    </button>
                  )}
                </p>
              )}

              {saveError && (
                <p className="text-sm text-red-700 dark:text-red-300 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900/60 rounded-lg px-3 py-2">
                  {saveError}
                </p>
              )}
            </div>
          </div>
        </div>
      )}

      {/* El resumen, tal como va a la segunda hoja */}
      {report && (
        <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800">
            <h2 className="font-semibold text-slate-800 dark:text-slate-100">Resumen</h2>

            <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
              Todas las tipificaciones, con las de los interesados en rojo. En
              el documento, la dinámica sale filtrada: solo las rojas y su
              total.
            </p>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 dark:bg-[#0f172a] border-b border-slate-200 dark:border-slate-800">
                <tr>
                  <th className="text-left font-medium text-slate-600 dark:text-slate-300 px-5 py-2">
                    Tipificación
                  </th>

                  <th className="text-right font-medium text-slate-600 dark:text-slate-300 px-3 py-2 whitespace-nowrap">
                    Cuenta de {report.valueLabel}
                  </th>

                  <th className="text-right font-medium text-slate-600 dark:text-slate-300 px-5 py-2">
                    Registros
                  </th>
                </tr>
              </thead>

              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {report.summary.map((row) => {
                  // Los interesados van en rojo, igual que en el documento: la
                  // fila entera, así que la tipificación y su número también
                  const interesada = report.interesadosKeys.has(row.key)

                  return (
                    <tr
                      key={row.key}
                      className={
                        interesada ? 'bg-red-100 text-red-800 dark:text-red-200 font-medium' : ''
                      }
                    >
                      <td className="px-5 py-2">
                        {row.label}

                        {!row.inCatalog && !interesada && (
                          <span className="ml-2 text-[10px] font-medium text-amber-700 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-900/60 rounded px-1.5 py-0.5">
                            fuera del catálogo
                          </span>
                        )}
                      </td>

                      <td className="px-3 py-2 text-right tabular-nums">
                        {row.count.toLocaleString('es-CO')}
                      </td>

                      <td
                        className={`px-5 py-2 text-right tabular-nums ${
                          interesada ? '' : 'text-slate-500 dark:text-slate-400'
                        }`}
                      >
                        {row.rows.toLocaleString('es-CO')}
                      </td>
                    </tr>
                  )
                })}

                {report.sinTipificar > 0 && (
                  <tr className="text-slate-400 dark:text-slate-500">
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

              <tfoot className="border-t-2 border-slate-300 dark:border-slate-700">
                <tr className="font-semibold text-slate-800 dark:text-slate-100">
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
        accent ? 'border-blue-200 dark:border-blue-900/60 bg-blue-50 dark:bg-blue-950/40' : 'border-slate-200 dark:border-slate-800'
      }`}
    >
      <p
        className={`text-2xl font-bold tabular-nums ${
          accent ? 'text-blue-700 dark:text-blue-300' : 'text-slate-800 dark:text-slate-100'
        }`}
      >
        {value.toLocaleString('es-CO')}
      </p>

      <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">{label}</p>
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
      <label className="text-sm text-slate-700 dark:text-slate-200 w-44 shrink-0">{label}</label>

      <select
        value={value}
        onChange={(event) => onChange(Number(event.target.value))}
        className="border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 max-w-md"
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

      <span className="text-xs text-slate-500 dark:text-slate-400">{hint}</span>

      {manual && (
        <button
          onClick={() => onChange(null)}
          className="text-xs font-medium text-blue-700 dark:text-blue-300 hover:underline"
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
      <div className="flex items-start justify-between gap-4 rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-4 py-3">
        <p className="text-sm text-red-700 dark:text-red-300">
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
    <div className="flex items-center gap-3 rounded-lg border border-slate-200 dark:border-slate-800 px-4 py-2.5">
      <span className="text-sm font-medium text-slate-800 dark:text-slate-100 truncate">
        {file.name}
      </span>

      <span
        className={`shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded ${
          file.origin === 'ocm'
            ? 'bg-blue-100 text-blue-700 dark:text-blue-300'
            : 'bg-slate-200 dark:bg-slate-700 text-slate-600 dark:text-slate-300'
        }`}
      >
        {file.origin === 'ocm' ? 'OCM' : 'Equipo'}
      </span>

      <span className="text-xs text-slate-500 dark:text-slate-400 shrink-0">
        {file.data.rows.length.toLocaleString('es-CO')} filas ·{' '}
        {file.data.headers.length} columnas
        {file.origin === 'ocm' ? '' : ` · hoja «${file.data.sheetName}»`}
      </span>

      <button
        onClick={onRemove}
        className="ml-auto text-xs text-slate-400 dark:text-slate-500 hover:text-red-600 shrink-0"
        title="Quitar"
      >
        ✕
      </button>
    </div>
  )
}

export default Tipificaciones
