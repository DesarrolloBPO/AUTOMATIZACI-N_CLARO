import { documents } from '../data/mockDocuments'

function ActivityTable() {
  return (
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
      <div className="p-5 border-b border-slate-200 dark:border-slate-800">
        <h3 className="font-semibold text-slate-800 dark:text-slate-100">
          Actividad reciente
        </h3>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 dark:bg-[#0f172a]">
            <tr>
              <th className="text-left px-5 py-3 text-slate-500 dark:text-slate-400 font-medium">
                Archivo
              </th>

              <th className="text-left px-5 py-3 text-slate-500 dark:text-slate-400 font-medium">
                Usuario
              </th>

              <th className="text-left px-5 py-3 text-slate-500 dark:text-slate-400 font-medium">
                Fecha
              </th>

              <th className="text-left px-5 py-3 text-slate-500 dark:text-slate-400 font-medium">
                Hora
              </th>

              <th className="text-left px-5 py-3 text-slate-500 dark:text-slate-400 font-medium">
                Estado
              </th>
            </tr>
          </thead>

          <tbody>
            {documents.map((document) => (
              <tr
                key={document.id}
                className="border-t border-slate-100 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/60"
              >
                <td className="px-5 py-4 font-medium text-slate-800 dark:text-slate-100">
                  {document.name}
                </td>

                <td className="px-5 py-4 text-slate-600 dark:text-slate-300">
                  {document.user}
                </td>

                <td className="px-5 py-4 text-slate-600 dark:text-slate-300">
                  {document.date}
                </td>

                <td className="px-5 py-4 text-slate-600 dark:text-slate-300">
                  {document.time}
                </td>

                <td className="px-5 py-4">
                  {document.status === 'success' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-green-100 text-green-700 dark:text-green-300">
                      Exitoso
                    </span>
                  )}

                  {document.status === 'pending' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-yellow-100 text-yellow-700">
                      Pendiente
                    </span>
                  )}

                  {document.status === 'error' && (
                    <span className="px-2.5 py-1 rounded-full text-xs bg-red-100 text-red-700 dark:text-red-300">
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