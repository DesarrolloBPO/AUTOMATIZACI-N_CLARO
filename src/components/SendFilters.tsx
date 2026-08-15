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
  'w-full border border-slate-300 rounded-lg px-3 py-2 text-sm text-slate-900 bg-white outline-none focus:ring-2 focus:ring-blue-500'

const labelClass = 'block text-sm font-medium text-slate-700 mb-2'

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

  return (
    <div className="border-b border-slate-200 bg-slate-50">

      <div className="px-5 py-3 flex flex-wrap items-center justify-between gap-3">
        <button
          onClick={() => setIsOpen((previous) => !previous)}
          className="flex items-center gap-2 text-sm font-semibold text-slate-700 hover:text-slate-900"
        >
          <span className="text-xs text-slate-400">
            {isOpen ? '▾' : '▸'}
          </span>

          Filtrar envíos

          <span className="font-normal text-slate-500">
            {hasFilters
              ? `· ${matched.toLocaleString('es-CO')} de ${total.toLocaleString('es-CO')}`
              : `· ${total.toLocaleString('es-CO')} en total`}
          </span>
        </button>

        {hasFilters && (
          <button
            onClick={onClear}
            className="px-3 py-1.5 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 bg-white hover:bg-slate-100"
          >
            Limpiar filtros
          </button>
        )}
      </div>

      {isOpen && (
        <div className="px-5 pb-5 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">

          {/* Canal, varios a la vez */}
          <div>
            <label className={labelClass}>
              Canal
            </label>

            <div className="relative">
              <button
                onClick={() => setChannelsOpen((previous) => !previous)}
                title="Elige uno o varios canales"
                className={`${fieldClass} flex items-center justify-between gap-2 text-left`}
              >
                <span className="truncate">
                  {channelsLabel}
                </span>

                <span className="text-xs text-slate-400 shrink-0">▾</span>
              </button>

              {channelsOpen && (
                <>
                  {/* Capa para cerrar al hacer clic afuera */}
                  <div
                    className="fixed inset-0 z-10"
                    onClick={() => setChannelsOpen(false)}
                  />

                  <div className="absolute left-0 right-0 mt-2 z-20 bg-white border border-slate-200 rounded-lg shadow-lg p-2">
                    {filters.channels.length > 0 && (
                      <button
                        onClick={() => onChange({ channels: [] })}
                        className="w-full text-left px-2 py-1.5 text-xs text-blue-700 hover:underline"
                      >
                        Quitar la selección
                      </button>
                    )}

                    {channels.map((item) => (
                      <label
                        key={item}
                        className="flex items-center gap-2 px-2 py-1.5 rounded hover:bg-slate-50 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={filters.channels.includes(item)}
                          onChange={() => toggleChannel(item)}
                          className="w-4 h-4 accent-blue-700 shrink-0"
                        />

                        <span className="text-sm text-slate-700">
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
          <div>
            <label className={labelClass}>
              Grupo
            </label>

            <select
              value={filters.group}
              onChange={(event) => onChange({ group: event.target.value })}
              className={fieldClass}
            >
              <option value="Todos">Todos</option>

              {groups.map((item) => (
                <option key={item} value={item}>
                  {item}
                </option>
              ))}
            </select>
          </div>

          {/* Rango de fechas */}
          <div>
            <label className={labelClass}>
              Desde
            </label>

            <input
              type="date"
              value={filters.dateFrom}
              max={filters.dateTo || undefined}
              onChange={(event) => onChange({ dateFrom: event.target.value })}
              className={fieldClass}
            />
          </div>

          <div>
            <label className={labelClass}>
              Hasta
            </label>

            <input
              type="date"
              value={filters.dateTo}
              min={filters.dateFrom || undefined}
              onChange={(event) => onChange({ dateTo: event.target.value })}
              className={fieldClass}
            />
          </div>

        </div>
      )}
    </div>
  )
}

export default SendFilters
