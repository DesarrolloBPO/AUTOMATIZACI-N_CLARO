import { documents } from '../data/mockDocuments'

function ActivityTable() {
  return (
    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
      <div className="p-5 border-b border-slate-200">
        <h3 className="font-semibold text-slate-800">
          Actividad reciente
        </h3>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50">
            <tr>
              <th className="text-left px-5 py-3 text-slate-500 font-medium">
                Archivo
              </th>

              <th className="text-left px-5 py-3 text-slate-500 font-medium">
                Usuario
              </th>

              <th className="text-left px-5 py-3 text-slate-500 font-medium">
                Fecha
              </th>

              <th className="text-left px-5 py-3 text-slate-500 font-medium">
                Hora
              </th>

              <th className="text-left px-5 py-3 text-slate-500 font-medium">
                Estado
              </th>
            </tr>
          </thead>

          <tbody>
            {documents.map((document) => (
              <tr
                key={document.id}
                className="border-t border-slate-100 hover:bg-slate-50"
              >
                <td className="px-5 py-4 font-medium text-slate-800">
                  {document.name}
                </td>

                <td className="px-5 py-4 text-slate-600">
                  {document.user}
                </td>

                <td className="px-5 py-4 text-slate-600">
                  {document.date}
                </td>

                <td className="px-5 py-4 text-slate-600">
                  {document.time}
                </td>

                <td className="px-5 py-4">
                  {document.status === 'success' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-green-100 text-green-700">
                      Exitoso
                    </span>
                  )}

                  {document.status === 'pending' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-yellow-100 text-yellow-700">
                      Pendiente
                    </span>
                  )}

                  {document.status === 'error' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-red-100 text-red-700">
                      Error
                    </span>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  )
}

export default ActivityTable