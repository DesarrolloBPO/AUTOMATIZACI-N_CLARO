import type { Channel } from '../data/sends'

interface SendFiltersProps {
  date: string
  channel: Channel | 'Todos'
  group: string
  minQuantity: string
  maxQuantity: string
  onDateChange: (value: string) => void
  onChannelChange: (value: Channel | 'Todos') => void
  onGroupChange: (value: string) => void
  onMinQuantityChange: (value: string) => void
  onMaxQuantityChange: (value: string) => void
  groups: string[]
}

function SendFilters({
  date,
  channel,
  group,
  minQuantity,
  maxQuantity,
  onDateChange,
  onChannelChange,
  onGroupChange,
  onMinQuantityChange,
  onMaxQuantityChange,
  groups,
}: SendFiltersProps) {
  return (
    <div className="bg-white border border-slate-200 rounded-xl p-5">
      <div className="flex items-center justify-between mb-5">
        <div>
          <h2 className="font-semibold text-slate-800">
            Filtrar envíos
          </h2>

          <p className="text-sm text-slate-500">
            Busca los envíos por sus datos principales
          </p>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-4">
        <div>
          <label className="block text-sm font-medium text-slate-700 mb-2">
            Fecha
          </label>

          <input
            type="date"
            value={date}
            onChange={(event) => onDateChange(event.target.value)}
            className="w-full border border-slate-300 rounded-lg px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500"
          />
        </div>

        <div>
          <label className="block text-sm font-medium text-slate-700 mb-2">
            Canal
          </label>

          <select
            value={channel}
            onChange={(event) =>
              onChannelChange(
                event.target.value as Channel | 'Todos',
              )
            }
            className="w-full border border-slate-300 rounded-lg px-3 py-2 bg-white outline-none focus:ring-2 focus:ring-blue-500"
          >
            <option value="Todos">Todos</option>
            <option value="WhatsApp">WhatsApp</option>
            <option value="SMS">SMS</option>
          </select>
        </div>

        <div>
          <label className="block text-sm font-medium text-slate-700 mb-2">
            Grupo
          </label>

          <select
            value={group}
            onChange={(event) => onGroupChange(event.target.value)}
            className="w-full border border-slate-300 rounded-lg px-3 py-2 bg-white outline-none focus:ring-2 focus:ring-blue-500"
          >
            <option value="Todos">Todos</option>

            {groups.map((item) => (
              <option key={item} value={item}>
                {item}
              </option>
            ))}
          </select>
        </div>

        <div>
          <label className="block text-sm font-medium text-slate-700 mb-2">
            Cantidad mínima
          </label>

          <input
            type="number"
            min="0"
            value={minQuantity}
            onChange={(event) =>
              onMinQuantityChange(event.target.value)
            }
            placeholder="Ej. 500"
            className="w-full border border-slate-300 rounded-lg px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500"
          />
        </div>

        <div>
          <label className="block text-sm font-medium text-slate-700 mb-2">
            Cantidad máxima
          </label>

          <input
            type="number"
            min="0"
            value={maxQuantity}
            onChange={(event) =>
              onMaxQuantityChange(event.target.value)
            }
            placeholder="Ej. 2000"
            className="w-full border border-slate-300 rounded-lg px-3 py-2 outline-none focus:ring-2 focus:ring-blue-500"
          />
        </div>
      </div>
    </div>
  )
}

export default SendFilters
