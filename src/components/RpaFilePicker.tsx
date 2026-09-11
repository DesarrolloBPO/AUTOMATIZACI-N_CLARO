import { useMemo, useRef, useState } from 'react'

import type { BuzonState } from '../hooks/useBuzon'
import type { FolderFeed } from '../hooks/useFolderFeed'
import type { RpaSource } from '../hooks/useRpaExcel'
import { buzonSource } from '../services/buzon'
import type { BuzonStage } from '../services/buzon'
import type { DriveItem } from '../services/graph'

/** De dónde salen los archivos que se van a dividir o unir */
type Origin = 'base-plana' | 'activos-ot' | 'buzon' | 'local'

/**
 * Las carpetas del buzón de las que tiene sentido tomar algo.
 *
 * `salida` va primera porque es el caso normal: lo que el robot terminó y hay
 * que volver a unir. Las otras están para rescatar algo suelto —una parte que
 * se quedó en la entrada, una vieja del histórico—.
 */
const BUZON_TABS: { stage: BuzonStage; label: string }[] = [
  { stage: 'salida', label: 'Terminados' },
  { stage: 'entrada', label: 'En espera' },
  { stage: 'trabajando', label: 'Trabajando' },
  { stage: 'historico', label: 'Histórico' },
]

interface RpaFilePickerProps {
  /** Unir acepta varios; dividir, uno solo */
  multiple: boolean
  selected: RpaSource[]
  onChange: (sources: RpaSource[]) => void
  basePlana: FolderFeed
  activosOt: FolderFeed
  buzon: BuzonState
  disabled?: boolean
}

function formatSize(bytes?: number | null) {
  if (!bytes) return ''

  const units = ['B', 'KB', 'MB', 'GB']
  let size = bytes
  let unit = 0

  while (size >= 1024 && unit < units.length - 1) {
    size /= 1024
    unit += 1
  }

  return `${size.toFixed(size < 10 && unit > 0 ? 1 : 0)} ${units[unit]}`
}

function formatDate(value: string) {
  return new Date(value).toLocaleDateString('es-CO', { dateStyle: 'short' })
}

/** Un archivo de SharePoint, como lo maneja el resto de la página */
function fromDriveItem(item: DriveItem): RpaSource {
  return {
    key: item.id,
    name: item.name,
    itemId: item.id,
    size: item.size ?? null,
  }
}

/**
 * Un archivo del equipo. La clave lleva tamaño y fecha para que dos archivos
 * distintos con el mismo nombre no se pisen en la lista.
 */
function fromFile(file: File): RpaSource {
  return {
    key: `local:${file.name}:${file.size}:${file.lastModified}`,
    name: file.name,
    itemId: null,
    size: file.size,
    file,
  }
}

const ACCEPT = '.xlsx,.xls,.csv,.txt'

/**
 * Elige los archivos con los que trabaja RPA Excel: los de las dos carpetas de
 * SharePoint —«Base Plana» y el consolidado de «Activos OT»—, los que los
 * robots dejaron en el buzón, o los del equipo.
 *
 * Se pueden mezclar: la lista de elegidos es una sola, y de cada archivo se
 * recuerda de dónde vino. De SharePoint depende que el resultado pueda volver
 * allá; del buzón, de qué robot y de qué carpeta hay que leerlo.
 */
function RpaFilePicker({
  multiple,
  selected,
  onChange,
  basePlana,
  activosOt,
  buzon,
  disabled = false,
}: RpaFilePickerProps) {
  const [origin, setOrigin] = useState<Origin>('base-plana')
  const [stage, setStage] = useState<BuzonStage>('salida')
  const [search, setSearch] = useState('')
  const [dragging, setDragging] = useState(false)

  /**
   * Las carpetas de SharePoint de las que se puede tomar una base.
   *
   * Las dos se leen y se pintan igual —cambia de dónde—, así que la pestaña
   * elegida decide con cuál se trabaja y el resto del panel es el mismo.
   */
  const carpetas: { origin: Origin; tab: string; name: string; feed: FolderFeed }[] = [
    {
      origin: 'base-plana',
      tab: 'Base Plana (SharePoint)',
      name: 'Base Plana',
      feed: basePlana,
    },
    {
      origin: 'activos-ot',
      tab: 'Activos OT',
      name: 'Activos OT',
      feed: activosOt,
    },
  ]

  /** La carpeta que se está viendo, o null si la pestaña no es de SharePoint */
  const carpeta = carpetas.find((opcion) => opcion.origin === origin) ?? null

  const inputRef = useRef<HTMLInputElement>(null)

  const chosen = useMemo(
    () => new Set(selected.map((source) => source.key)),
    [selected],
  )

  /** La lista tal cual viene del hook: se lee por referencia, no se copia */
  const files = carpeta?.feed.files

  const matches = useMemo(() => {
    const lista = files ?? []
    const needle = search.trim().toLowerCase()

    if (!needle) return lista

    return lista.filter((item) => item.name.toLowerCase().includes(needle))
  }, [files, search])

  /** Los archivos del buzón de la carpeta elegida, robot por robot */
  const buzonMatches = useMemo(() => {
    const needle = search.trim().toLowerCase()

    return buzon.rpas.flatMap((rpa) =>
      rpa.stages[stage]
        .filter((file) => !needle || file.name.toLowerCase().includes(needle))
        .map((file) => ({ rpa: rpa.id, file })),
    )
  }, [buzon.rpas, search, stage])

  /** Suma o quita un archivo; en modo simple siempre reemplaza al anterior */
  const toggle = (source: RpaSource) => {
    if (!multiple) {
      onChange(chosen.has(source.key) ? [] : [source])
      return
    }

    onChange(
      chosen.has(source.key)
        ? selected.filter((item) => item.key !== source.key)
        : [...selected, source],
    )
  }

  const addFiles = (list: FileList | null) => {
    if (!list?.length) return

    const incoming = [...list].map(fromFile)

    if (!multiple) {
      onChange(incoming.slice(0, 1))
      return
    }

    onChange([
      ...selected,
      ...incoming.filter((source) => !chosen.has(source.key)),
    ])
  }

  const tabClass = (value: Origin) =>
    `px-4 py-2 text-sm font-medium border-b-2 transition-colors ${
      origin === value
        ? 'border-blue-700 text-blue-700 dark:text-blue-300'
        : 'border-transparent text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200'
    }`

  return (
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">

      {/* Origen de los archivos */}
      <div className="flex items-center gap-1 px-3 border-b border-slate-200 dark:border-slate-800">
        {carpetas.map((opcion) => (
          <button
            key={opcion.origin}
            onClick={() => setOrigin(opcion.origin)}
            className={tabClass(opcion.origin)}
          >
            {opcion.tab}
          </button>
        ))}

        <button
          onClick={() => setOrigin('buzon')}
          className={tabClass('buzon')}
        >
          Buzón AuRPA
        </button>

        <button
          onClick={() => setOrigin('local')}
          className={tabClass('local')}
        >
          Mi equipo
        </button>

        {carpeta && (
          <button
            onClick={() => void carpeta.feed.refresh(true)}
            disabled={carpeta.feed.status === 'loading'}
            className="ml-auto text-xs font-medium text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 disabled:opacity-50"
          >
            {carpeta.feed.status === 'loading' ? 'Leyendo…' : 'Actualizar'}
          </button>
        )}

        {origin === 'buzon' && (
          <button
            onClick={() => void buzon.refresh()}
            disabled={buzon.status === 'loading'}
            className="ml-auto text-xs font-medium text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 disabled:opacity-50"
          >
            {buzon.status === 'loading' ? 'Leyendo…' : 'Actualizar'}
          </button>
        )}
      </div>

      {carpeta ? (
        <div className="p-4 space-y-3">

          {carpeta.feed.error && (
            <p className="text-sm text-red-700 dark:text-red-300 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900/60 rounded-lg px-3 py-2">
              {carpeta.feed.error}
            </p>
          )}

          <input
            value={search}
            onChange={(event) => setSearch(event.target.value)}
            placeholder="Buscar archivo…"
            className="w-full border border-slate-300 dark:border-slate-700 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
          />

          <div className="max-h-72 overflow-y-auto border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
            {carpeta.feed.status === 'loading' && matches.length === 0 && (
              <p className="px-3 py-6 text-sm text-slate-500 dark:text-slate-400 text-center">
                Leyendo la carpeta…
              </p>
            )}

            {carpeta.feed.status !== 'loading' && matches.length === 0 && (
              <p className="px-3 py-6 text-sm text-slate-500 dark:text-slate-400 text-center">
                {!files?.length
                  ? `No hay archivos en la carpeta ${carpeta.name}.`
                  : 'Ningún archivo coincide con la búsqueda.'}
              </p>
            )}

            {matches.map((item) => {
              const isChosen = chosen.has(item.id)

              return (
                <button
                  key={item.id}
                  onClick={() => toggle(fromDriveItem(item))}
                  disabled={disabled}
                  className={`w-full flex items-center gap-3 px-3 py-2 text-left transition-colors disabled:opacity-50 ${
                    isChosen ? 'bg-blue-50 dark:bg-blue-950/40' : 'hover:bg-slate-50 dark:hover:bg-slate-800/60'
                  }`}
                >
                  <span
                    className={`w-4 h-4 shrink-0 border flex items-center justify-center text-[10px] text-white ${
                      multiple ? 'rounded' : 'rounded-full'
                    } ${
                      isChosen
                        ? 'bg-blue-700 border-blue-700'
                        : 'border-slate-300 dark:border-slate-700'
                    }`}
                  >
                    {isChosen && '✓'}
                  </span>

                  <span className="flex-1 min-w-0">
                    <span className="block text-sm text-slate-800 dark:text-slate-100 truncate">
                      {item.name}
                    </span>

                    <span className="block text-xs text-slate-500 dark:text-slate-400">
                      {formatDate(item.lastModifiedDateTime)}
                      {item.size ? ` · ${formatSize(item.size)}` : ''}
                    </span>
                  </span>
                </button>
              )
            })}
          </div>

          {carpeta.feed.url && (
            <a
              href={carpeta.feed.url}
              target="_blank"
              rel="noreferrer"
              className="inline-block text-xs font-medium text-blue-700 dark:text-blue-300 hover:underline"
            >
              Abrir {carpeta.name} en SharePoint ↗
            </a>
          )}

        </div>
      ) : origin === 'buzon' ? (
        <div className="p-4 space-y-3">

          {buzon.error && (
            <p className="text-sm text-red-700 dark:text-red-300 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900/60 rounded-lg px-3 py-2">
              {buzon.error}
            </p>
          )}

          {/* De qué carpeta del robot se toma */}
          <div className="flex flex-wrap gap-2">
            {BUZON_TABS.map((tab) => (
              <button
                key={tab.stage}
                onClick={() => setStage(tab.stage)}
                className={`px-3 py-1.5 rounded-lg border text-xs font-medium transition-colors ${
                  stage === tab.stage
                    ? 'bg-blue-700 border-blue-700 text-white'
                    : 'border-slate-300 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800/60'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          <input
            value={search}
            onChange={(event) => setSearch(event.target.value)}
            placeholder="Buscar archivo…"
            className="w-full border border-slate-300 dark:border-slate-700 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
          />

          <div className="max-h-72 overflow-y-auto border border-slate-200 dark:border-slate-800 rounded-lg divide-y divide-slate-100 dark:divide-slate-800">
            {buzonMatches.length === 0 && (
              <p className="px-3 py-6 text-sm text-slate-500 dark:text-slate-400 text-center">
                {buzon.status === 'loading'
                  ? 'Leyendo el buzón…'
                  : stage === 'salida'
                    ? 'Ningún robot ha devuelto archivos todavía.'
                    : 'No hay archivos en esa carpeta.'}
              </p>
            )}

            {buzonMatches.map(({ rpa, file }) => {
              const source = buzonSource(rpa, stage, file)
              const isChosen = chosen.has(source.key)

              return (
                <button
                  key={source.key}
                  onClick={() => toggle(source)}
                  disabled={disabled}
                  className={`w-full flex items-center gap-3 px-3 py-2 text-left transition-colors disabled:opacity-50 ${
                    isChosen ? 'bg-blue-50 dark:bg-blue-950/40' : 'hover:bg-slate-50 dark:hover:bg-slate-800/60'
                  }`}
                >
                  <span
                    className={`w-4 h-4 shrink-0 border flex items-center justify-center text-[10px] text-white ${
                      multiple ? 'rounded' : 'rounded-full'
                    } ${
                      isChosen
                        ? 'bg-blue-700 border-blue-700'
                        : 'border-slate-300 dark:border-slate-700'
                    }`}
                  >
                    {isChosen && '✓'}
                  </span>

                  <span className="shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300">
                    {rpa}
                  </span>

                  <span className="flex-1 min-w-0">
                    <span className="block text-sm text-slate-800 dark:text-slate-100 truncate">
                      {file.name}
                    </span>

                    <span className="block text-xs text-slate-500 dark:text-slate-400">
                      {formatDate(file.modifiedAt)}
                      {file.size ? ` · ${formatSize(file.size)}` : ''}
                    </span>
                  </span>
                </button>
              )
            })}
          </div>

          <p className="text-xs text-slate-500 dark:text-slate-400">
            Lo que los robots devuelven queda en «Terminados», que es la carpeta
            <span className="font-medium"> salida</span>. Se eligen todas las
            partes de una misma base y se unen como siempre.
          </p>

        </div>
      ) : (
        <div className="p-4">
          <div
            onDragOver={(event) => {
              event.preventDefault()
              setDragging(true)
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault()
              setDragging(false)
              addFiles(event.dataTransfer.files)
            }}
            onClick={() => inputRef.current?.click()}
            className={`border-2 border-dashed rounded-lg px-4 py-10 text-center cursor-pointer transition-colors ${
              dragging
                ? 'border-blue-500 bg-blue-50 dark:bg-blue-950/40'
                : 'border-slate-300 dark:border-slate-700 hover:border-slate-400 hover:bg-slate-50 dark:hover:bg-slate-800/60'
            }`}
          >
            <p className="text-sm font-medium text-slate-700 dark:text-slate-200">
              Arrastra {multiple ? 'los archivos' : 'el archivo'} aquí
            </p>

            <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
              o haz clic para buscarlos en el equipo · .xlsx, .xls, .csv, .txt
            </p>
          </div>

          <input
            ref={inputRef}
            type="file"
            accept={ACCEPT}
            multiple={multiple}
            className="hidden"
            onChange={(event) => {
              addFiles(event.target.files)
              // Que volver a elegir el mismo archivo dispare el cambio
              event.target.value = ''
            }}
          />
        </div>
      )}

      {/* Lo que quedó elegido, sin importar de dónde salió */}
      {selected.length > 0 && (
        <div className="border-t border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-[#0f172a] px-4 py-3">
          <div className="flex items-center justify-between mb-2">
            <p className="text-xs font-medium text-slate-600 dark:text-slate-300">
              {selected.length === 1
                ? '1 archivo elegido'
                : `${selected.length} archivos elegidos`}
            </p>

            <button
              onClick={() => onChange([])}
              disabled={disabled}
              className="text-xs font-medium text-slate-500 dark:text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 disabled:opacity-50"
            >
              Limpiar
            </button>
          </div>

          <ul className="space-y-1">
            {selected.map((source, index) => (
              <li
                key={source.key}
                className="flex items-center gap-2 text-sm text-slate-700 dark:text-slate-200"
              >
                {multiple && (
                  <span className="text-xs text-slate-400 dark:text-slate-500 w-5 shrink-0">
                    {index + 1}.
                  </span>
                )}

                <span className="truncate">{source.name}</span>

                <span
                  className={`shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded ${
                    source.itemId
                      ? 'bg-blue-100 text-blue-700 dark:text-blue-300'
                      : source.buzon
                        ? 'bg-green-100 text-green-700 dark:text-green-300'
                        : 'bg-slate-200 dark:bg-slate-700 text-slate-600 dark:text-slate-300'
                  }`}
                >
                  {source.itemId
                    ? 'SharePoint'
                    : source.buzon
                      ? `${source.buzon.rpa} · ${source.buzon.stage}`
                      : 'Equipo'}
                </span>

                <button
                  onClick={() => toggle(source)}
                  disabled={disabled}
                  className="ml-auto shrink-0 text-xs text-slate-400 dark:text-slate-500 hover:text-red-600 disabled:opacity-50"
                  title="Quitar"
                >
                  ✕
                </button>
              </li>
            ))}
          </ul>
        </div>
      )}

    </div>
  )
}

export default RpaFilePicker
