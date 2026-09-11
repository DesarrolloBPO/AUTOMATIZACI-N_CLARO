import { useState } from 'react'

import { channels } from '../data/sends'
import type { Channel } from '../data/sends'
import { hasActiveFilters } from '../data/filters'
import type { FilterState } from '../data/filters'

interface SendFiltersProps {
  filters: FilterState
  groups: string[]
  /** Cuántos envíos quedan tras aplicar los filtros, sobre el total */
  matched: number
  total: number
  onChange: (changes: Partial<FilterState>) => void
  onClear: () => void
}

/**
 * Los controles llevan color de texto explícito: el contenedor de la app pone
 * text-white en modo oscuro y, sobre el fondo blanco de la tarjeta, el texto
 * quedaba invisible.
 */
const fieldClass =
  'border border-slate-300 dark:border-slate-700 rounded-lg px-3 py-2 text-sm text-slate-900 dark:text-white bg-white dark:bg-[#111827] outline-none focus:ring-2 focus:ring-blue-500'

/** Los dos días van estrechos: un input de fecha no necesita más ancho */
const dateClass =
  'border border-slate-300 dark:border-slate-700 rounded-lg px-2 py-1.5 text-sm text-slate-900 dark:text-white bg-white dark:bg-[#111827] outline-none focus:ring-2 focus:ring-blue-500 w-[132px]'

const labelClass = 'block text-sm font-medium text-slate-700 dark:text-slate-200 mb-2'

/**
 * El día de hoy, y el de hace N días, en formato yyyy-mm-dd.
 *
 * Se arma con getFullYear/getMonth/getDate —la hora del equipo— y no con
 * toISOString: por UTC, «hoy» se correría al día siguiente desde las 7 de la
 * noche en Colombia y los atajos traerían el día equivocado.
 */
function hace(dias: number) {
  const date = new Date()

  date.setDate(date.getDate() - dias)

  const pad = (value: number) => String(value).padStart(2, '0')

  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
}

/**
 * Panel de filtros. Va dentro de la tarjeta de envíos registrados, así que no
 * lleva marco propio: solo la línea que lo separa de la tabla.
 */
function SendFilters({
  filters,
  groups,
  matched,
  total,
  onChange,
  onClear,
}: SendFiltersProps) {
  const hasFilters = hasActiveFilters(filters)

  const [isOpen, setIsOpen] = useState(true)

  /** Desplegable de canales, con casillas para marcar varios */
  const [channelsOpen, setChannelsOpen] = useState(false)

  const toggleChannel = (item: Channel) => {
    onChange({
      channels: filters.channels.includes(item)
        ? filters.channels.filter((channel) => channel !== item)
        : [...filters.channels, item],
    })
  }

  const channelsLabel =
    filters.channels.length === 0
      ? 'Todos'
      : filters.channels.length === 1
        ? filters.channels[0]
        : `${filters.channels.length} canales`

  /** Los rangos que se miran casi siempre, sin abrir el calendario */
  const presets = [
    { label: 'Hoy', from: hace(0), to: hace(0) },
    { label: 'Ayer', from: hace(1), to: hace(1) },
    { label: 'Últimos 7 días', from: hace(6), to: hace(0) },
  ]

  /** Volver a pulsar el atajo que ya está puesto quita el rango */
  const applyPreset = (from: string, to: string) => {
    const active = filters.dateFrom === from && filters.dateTo === to

    onChange(active ? { dateFrom: '', dateTo: '' } : { dateFrom: from, dateTo: to })
  }

  return (
    <div className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-[#0f172a]">

      <div className="px-5 py-3 flex flex-wrap items-center justify-between gap-3">
        <button
          onClick={() => setIsOpen((previous) => !previous)}
          className="flex items-center gap-2 text-sm font-semibold text-slate-700 dark:text-slate-200 hover:text-slate-900 dark:hover:text-white"
        >
          <span className="text-xs text-slate-400 dark:text-slate-500">
            {isOpen ? '▾' : '▸'}
          </span>

          Filtrar envíos

          <span className="font-normal text-slate-500 dark:text-slate-400">
            {hasFilters
              ? `· ${matched.toLocaleString('es-CO')} de ${total.toLocaleString('es-CO')}`
              : `· ${total.toLocaleString('es-CO')} en total`}
          </span>
        </button>

        {hasFilters && (
          <button
            onClick={onClear}
            className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 bg-white dark:bg-[#111827] hover:bg-slate-100 dark:hover:bg-slate-800"
          >
            Limpiar filtros
          </button>
        )}
      </div>

      {isOpen && (
        <div className="px-5 pb-5 flex flex-wrap items-end gap-4">

          {/* Canal, varios a la vez */}
          <div className="w-full sm:w-52">
            <label className={labelClass}>
              Canal
            </label>

            <div className="relative">
              <button
                onClick={() => setChannelsOpen((previous) => !previous)}
                title="Elige uno o varios canales"
                className={`${fieldClass} w-full flex items-center justify-between gap-2 text-left`}
              >
                <span className="truncate">
                  {channelsLabel}
                </span>

                <span className="text-xs text-slate-400 dark:text-slate-500 shrink-0">▾</span>
              </button>

              {channelsOpen && (
                <>
                  {/* Capa para cerrar al hacer clic afuera */}
                  <div
                    className="fixed inset-0 z-10"
                    onClick={() => setChannelsOpen(false)}
                  />

                  <div className="absolute left-0 right-0 mt-2 z-20 bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-lg shadow-lg p-2">
                    {filters.channels.length > 0 && (
                      <button
                        onClick={() => onChange({ channels: [] })}
                        className="w-full text-left px-2 py-1.5 text-xs text-blue-700 dark:text-blue-300 hover:underline"
                      >
                        Quitar la selección
                      </button>
                    )}

                    {channels.map((item) => (
                      <label
                        key={item}
                        className="flex items-center gap-2 px-2 py-1.5 rounded hover:bg-slate-50 dark:hover:bg-slate-800/60 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={filters.channels.includes(item)}
                          onChange={() => toggleChannel(item)}
                          className="w-4 h-4 accent-blue-700 shrink-0"
                        />

                        <span className="text-sm text-slate-700 dark:text-slate-200">
                          {item}
                        </span>
                      </label>
                    ))}
                  </div>
                </>
              )}
            </div>
          </div>

          {/* Grupo */}
          <div className="w-full sm:w-52">
            <label className={labelClass}>
              Grupo
            </label>

            <select
              value={filters.group}
              onChange={(event) => onChange({ group: event.target.value })}
              className={`${fieldClass} w-full`}
            >
              <option value="Todos">Todos</option>

              {groups.map((item) => (
                <option key={item} value={item}>
                  {item}
                </option>
              ))}
            </select>
          </div>

          {/* Rango de fechas: los dos días juntos, que ocupan poco */}
          <div>
            <label className={labelClass}>
              Fecha
            </label>

            <div className="flex items-center gap-2">
              <input
                type="date"
                value={filters.dateFrom}
                max={filters.dateTo || undefined}
                title="Desde"
                onChange={(event) => onChange({ dateFrom: event.target.value })}
                className={dateClass}
              />

              <span className="text-sm text-slate-400 dark:text-slate-500">–</span>

              <input
                type="date"
                value={filters.dateTo}
                min={filters.dateFrom || undefined}
                title="Hasta"
                onChange={(event) => onChange({ dateTo: event.target.value })}
                className={dateClass}
              />
            </div>
          </div>

          {/* Atajos de fecha, los mismos que en Novedades */}
          <div className="flex items-center gap-2">
            {presets.map(({ label, from, to }) => {
              const active = filters.dateFrom === from && filters.dateTo === to

              return (
                <button
                  key={label}
                  onClick={() => applyPreset(from, to)}
                  className={`px-2.5 py-1.5 text-xs font-medium rounded-lg border transition-colors ${
                    active
                      ? 'border-blue-600 bg-blue-600 text-white'
                      : 'border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111827] text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800'
                  }`}
                >
                  {label}
                </button>
              )
            })}
          </div>

        </div>
      )}
    </div>
  )
}

export default SendFilters
