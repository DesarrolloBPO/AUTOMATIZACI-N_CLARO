import type { SendRecord } from '../data/sends'

interface SendTableProps {
  sends: SendRecord[]
}

function SendTable({ sends }: SendTableProps) {
  return (
    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
      <div className="px-5 py-4 border-b border-slate-200">
        <h2 className="font-semibold text-slate-800">
          Envíos registrados
        </h2>

        <p className="text-sm text-slate-500 mt-1">
          {sends.length} registros encontrados
        </p>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full">
          <thead className="bg-slate-50">
            <tr>
              <th className="text-left px-5 py-3 text-sm font-medium text-slate-500">
                Fecha
              </th>

              <th className="text-left px-5 py-3 text-sm font-medium text-slate-500">
                Canal
              </th>

              <th className="text-left px-5 py-3 text-sm font-medium text-slate-500">
                Hora
              </th>

              <th className="text-left px-5 py-3 text-sm font-medium text-slate-500">
                Grupo
              </th>

              <th className="text-right px-5 py-3 text-sm font-medium text-slate-500">
                Cantidad
              </th>
            </tr>
          </thead>

          <tbody>
            {sends.map((send) => (
              <tr
                key={send.id}
                className="border-t border-slate-100 hover:bg-slate-50"
              >
                <td className="px-5 py-4 text-sm text-slate-700">
                  {send.date}
                </td>

                <td className="px-5 py-4">
                  <span
                    className={`px-2.5 py-1 rounded-full text-xs font-medium ${
                      send.channel === 'WhatsApp'
                        ? 'bg-green-100 text-green-700'
                        : 'bg-blue-100 text-blue-700'
                    }`}
                  >
                    {send.channel}
                  </span>
                </td>

                <td className="px-5 py-4 text-sm text-slate-700">
                  {send.time}
                </td>

                <td className="px-5 py-4 text-sm text-slate-700">
                  {send.group}
                </td>

                <td className="px-5 py-4 text-sm font-semibold text-slate-800 text-right">
                  {send.quantity.toLocaleString('es-CO')}
                </td>
              </tr>
            ))}

            {sends.length === 0 && (
              <tr>
                <td
                  colSpan={5}
                  className="px-5 py-10 text-center text-slate-500"
                >
                  No se encontraron envíos con los filtros seleccionados.
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}

export default SendTable
