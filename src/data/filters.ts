import type { Channel } from './sends'

/** Lo que el usuario tiene puesto en el panel de filtros */
export interface FilterState {
  /** Canales elegidos; la lista vacía significa todos */
  channels: Channel[]
  group: string
  /** Rango de fechas, en formato yyyy-mm-dd; vacío significa sin límite */
  dateFrom: string
  dateTo: string
}

export const emptyFilters: FilterState = {
  channels: [],
  group: 'Todos',
  dateFrom: '',
  dateTo: '',
}

/** Si no hay ningún filtro puesto no hace falta mostrar el botón de limpiar */
export function hasActiveFilters(filters: FilterState) {
  return (
    filters.channels.length > 0 ||
    filters.group !== 'Todos' ||
    filters.dateFrom !== '' ||
    filters.dateTo !== ''
  )
}
