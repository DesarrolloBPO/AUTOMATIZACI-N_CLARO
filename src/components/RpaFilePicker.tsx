import { useMemo, useRef, useState } from 'react'

import type { BasePlanaData } from '../hooks/useBasePlana'
import type { RpaSource } from '../hooks/useRpaExcel'
import type { DriveItem } from '../services/graph'

/** De dónde salen los archivos que se van a dividir o unir */
type Origin = 'sharepoint' | 'local'

interface RpaFilePickerProps {
  /** Unir acepta varios; dividir, uno solo */
  multiple: boolean
  selected: RpaSource[]
  onChange: (sources: RpaSource[]) => void
  basePlana: BasePlanaData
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
 * Elige los archivos con los que trabaja RPA Excel: los de la carpeta «Base
 * Plana» de SharePoint, o los del equipo.
 *
 * Se pueden mezclar: la lista de elegidos es una sola, y de cada archivo se
 * recuerda si vino de SharePoint, que es lo que decide si el resultado puede
 * volver allá.
 */
function RpaFilePicker({
  multiple,
  selected,
  onChange,
  basePlana,
  disabled = false,
}: RpaFilePickerProps) {
  const [origin, setOrigin] = useState<Origin>('sharepoint')
  const [search, setSearch] = useState('')
  const [dragging, setDragging] = useState(false)

  const inputRef = useRef<HTMLInputElement>(null)

  const chosen = useMemo(
    () => new Set(selected.map((source) => source.key)),
    [selected],
  )

  const matches = useMemo(() => {
    const needle = search.trim().toLowerCase()

    if (!needle) return basePlana.files

    return basePlana.files.filter((item) =>
      item.name.toLowerCase().includes(needle),
    )
  }, [basePlana.files, search])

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
        ? 'border-blue-700 text-blue-700'
        : 'border-transparent text-slate-500 hover:text-slate-700'
    }`

  return (
    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">

      {/* Origen de los archivos */}
      <div className="flex items-center gap-1 px-3 border-b border-slate-200">
        <button
          onClick={() => setOrigin('sharepoint')}
          className={tabClass('sharepoint')}
        >
          Base Plana (SharePoint)
        </button>

        <button
          onClick={() => setOrigin('local')}
          className={tabClass('local')}
        >
          Mi equipo
        </button>

        {origin === 'sharepoint' && (
          <button
            onClick={() => void basePlana.refresh(true)}
            disabled={basePlana.status === 'loading'}
            className="ml-auto text-xs font-medium text-slate-500 hover:text-slate-700 disabled:opacity-50"
          >
            {basePlana.status === 'loading' ? 'Leyendo…' : 'Actualizar'}
          </button>
        )}
      </div>

      {origin === 'sharepoint' ? (
        <div className="p-4 space-y-3">

          {basePlana.error && (
            <p className="text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
              {basePlana.error}
            </p>
          )}

          <input
            value={search}
            onChange={(event) => setSearch(event.target.value)}
            placeholder="Buscar archivo…"
            className="w-full border border-slate-300 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
          />

          <div className="max-h-72 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-100">
            {basePlana.status === 'loading' && matches.length === 0 && (
              <p className="px-3 py-6 text-sm text-slate-500 text-center">
                Leyendo la carpeta…
              </p>
            )}

            {basePlana.status !== 'loading' && matches.length === 0 && (
              <p className="px-3 py-6 text-sm text-slate-500 text-center">
                {basePlana.files.length === 0
                  ? 'No hay archivos en la carpeta Base Plana.'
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
                    isChosen ? 'bg-blue-50' : 'hover:bg-slate-50'
                  }`}
                >
                  <span
                    className={`w-4 h-4 shrink-0 border flex items-center justify-center text-[10px] text-white ${
                      multiple ? 'rounded' : 'rounded-full'
                    } ${
                      isChosen
                        ? 'bg-blue-700 border-blue-700'
                        : 'border-slate-300'
                    }`}
                  >
                    {isChosen && '✓'}
                  </span>

                  <span className="flex-1 min-w-0">
                    <span className="block text-sm text-slate-800 truncate">
                      {item.name}
                    </span>

                    <span className="block text-xs text-slate-500">
                      {formatDate(item.lastModifiedDateTime)}
                      {item.size ? ` · ${formatSize(item.size)}` : ''}
                    </span>
                  </span>
                </button>
              )
            })}
          </div>

          {basePlana.url && (
            <a
              href={basePlana.url}
              target="_blank"
              rel="noreferrer"
              className="inline-block text-xs font-medium text-blue-700 hover:underline"
            >
              Abrir la carpeta en SharePoint ↗
            </a>
          )}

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
                ? 'border-blue-500 bg-blue-50'
                : 'border-slate-300 hover:border-slate-400 hover:bg-slate-50'
            }`}
          >
            <p className="text-sm font-medium text-slate-700">
              Arrastra {multiple ? 'los archivos' : 'el archivo'} aquí
            </p>

            <p className="text-xs text-slate-500 mt-1">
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
        <div className="border-t border-slate-200 bg-slate-50 px-4 py-3">
          <div className="flex items-center justify-between mb-2">
            <p className="text-xs font-medium text-slate-600">
              {selected.length === 1
                ? '1 archivo elegido'
                : `${selected.length} archivos elegidos`}
            </p>

            <button
              onClick={() => onChange([])}
              disabled={disabled}
              className="text-xs font-medium text-slate-500 hover:text-slate-700 disabled:opacity-50"
            >
              Limpiar
            </button>
          </div>

          <ul className="space-y-1">
            {selected.map((source, index) => (
              <li
                key={source.key}
                className="flex items-center gap-2 text-sm text-slate-700"
              >
                {multiple && (
                  <span className="text-xs text-slate-400 w-5 shrink-0">
                    {index + 1}.
                  </span>
                )}

                <span className="truncate">{source.name}</span>

                <span
                  className={`shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded ${
                    source.itemId
                      ? 'bg-blue-100 text-blue-700'
                      : 'bg-slate-200 text-slate-600'
                  }`}
                >
                  {source.itemId ? 'SharePoint' : 'Equipo'}
                </span>

                <button
                  onClick={() => toggle(source)}
                  disabled={disabled}
                  className="ml-auto shrink-0 text-xs text-slate-400 hover:text-red-600 disabled:opacity-50"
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
