import type { BuzonRpa, BuzonStage } from '../services/buzon'
import type { BuzonState } from '../hooks/useBuzon'

interface BuzonPanelProps {
  buzon: BuzonState
  /** Para poder tomar de aquí lo que se va a unir */
  onUseSalida?: (rpa: BuzonRpa) => void
}

/** Las tres carpetas que cuentan el recorrido de un archivo */
const FLOW: { stage: BuzonStage; label: string; tone: string }[] = [
  { stage: 'entrada', label: 'En espera', tone: 'text-amber-700 bg-amber-50 border-amber-200' },
  { stage: 'trabajando', label: 'Trabajando', tone: 'text-blue-700 bg-blue-50 border-blue-200' },
  { stage: 'salida', label: 'Terminados', tone: 'text-green-700 bg-green-50 border-green-200' },
]

function formatSize(bytes: number) {
  if (!bytes) return '0 B'

  const units = ['B', 'KB', 'MB', 'GB']
  let size = bytes
  let unit = 0

  while (size >= 1024 && unit < units.length - 1) {
    size /= 1024
    unit += 1
  }

  return `${size.toFixed(size < 10 && unit > 0 ? 1 : 0)} ${units[unit]}`
}

function formatTime(value: string) {
  return new Date(value).toLocaleString('es-CO', {
    dateStyle: 'short',
    timeStyle: 'short',
  })
}

/**
 * El buzón de los robots: qué tiene cada RPA en la mano.
 *
 * Es la otra mitad de RPA Excel. Dividir deja una parte en la `entrada` de cada
 * robot; de ahí en adelante el que mueve los archivos es el robot, y esta
 * pantalla es la forma de ver que se los llevó:
 *
 *     entrada  →  trabajando  →  salida
 *
 * Se refresca sola cada pocos segundos (useBuzon), así que después de repartir
 * no hay que recargar nada para ver si los robots arrancaron.
 */
function BuzonPanel({ buzon, onUseSalida }: BuzonPanelProps) {
  return (
    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">

      <div className="px-5 py-4 border-b border-slate-200 flex items-start gap-4">
        <div className="min-w-0">
          <h2 className="font-semibold text-slate-800">
            Buzón de los robots (AuRPA)
          </h2>

          <p className="text-sm text-slate-500 mt-1">
            Cada parte que sale de dividir entra por la carpeta{' '}
            <span className="font-medium">entrada</span> de su robot. El robot la
            pasa a <span className="font-medium">trabajando</span> y la devuelve
            en <span className="font-medium">salida</span>, que es lo que después
            se vuelve a unir.
          </p>

          {buzon.path && (
            <p className="text-xs text-slate-400 mt-1 truncate" title={buzon.path}>
              {buzon.path}
            </p>
          )}
        </div>

        <div className="ml-auto shrink-0 text-right">
          <button
            onClick={() => void buzon.refresh()}
            disabled={buzon.status === 'loading'}
            className="text-xs font-medium text-slate-500 hover:text-slate-700 disabled:opacity-50"
          >
            {buzon.status === 'loading' ? 'Leyendo…' : 'Actualizar'}
          </button>

          {buzon.lastSync && (
            <p className="text-[11px] text-slate-400 mt-1">
              {buzon.lastSync.toLocaleTimeString('es-CO')}
            </p>
          )}
        </div>
      </div>

      <div className="p-5 space-y-4">

        {buzon.error && (
          <p className="text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {buzon.error}
          </p>
        )}

        {!buzon.error && buzon.rpas.length === 0 && (
          <p className="text-sm text-slate-500">
            {buzon.status === 'loading'
              ? 'Leyendo el buzón…'
              : 'Todavía no hay robots en el buzón. El primero se crea solo al ' +
                'dividir una base con el reparto al buzón activado.'}
          </p>
        )}

        <div className="grid gap-4 sm:grid-cols-2">
          {buzon.rpas.map((rpa) => (
            <div
              key={rpa.id}
              className="border border-slate-200 rounded-lg overflow-hidden"
            >
              <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center gap-2">
                <span className="font-semibold text-slate-800">{rpa.id}</span>

                {rpa.enCurso > 0 && (
                  <span className="w-2 h-2 rounded-full bg-blue-600 animate-pulse" />
                )}

                {onUseSalida && rpa.terminados > 0 && (
                  <button
                    onClick={() => onUseSalida(rpa)}
                    className="ml-auto text-xs font-medium text-blue-700 hover:underline"
                  >
                    Usar sus {rpa.terminados} terminado
                    {rpa.terminados === 1 ? '' : 's'}
                  </button>
                )}
              </div>

              <div className="px-4 py-3 grid grid-cols-3 gap-2">
                {FLOW.map(({ stage, label, tone }) => (
                  <div
                    key={stage}
                    className={`border rounded-lg px-2 py-2 text-center ${tone}`}
                  >
                    <p className="text-lg font-bold leading-none">
                      {rpa.stages[stage].length}
                    </p>

                    <p className="text-[11px] mt-1">{label}</p>
                  </div>
                ))}
              </div>

              {/* Lo último de cada carpeta, para reconocer qué archivo es */}
              <ul className="px-4 pb-3 space-y-1">
                {FLOW.flatMap(({ stage }) =>
                  rpa.stages[stage].slice(0, 2).map((file) => (
                    <li
                      key={`${stage}:${file.name}`}
                      className="flex items-center gap-2 text-xs text-slate-600"
                    >
                      <span className="shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded bg-slate-100 text-slate-500">
                        {stage}
                      </span>

                      <span className="truncate" title={file.name}>
                        {file.name}
                      </span>

                      <span className="ml-auto shrink-0 text-slate-400">
                        {formatSize(file.size)}
                      </span>
                    </li>
                  )),
                )}

                {rpa.pendientes + rpa.enCurso + rpa.terminados === 0 && (
                  <li className="text-xs text-slate-400">
                    Sin archivos. Este robot está libre.
                  </li>
                )}
              </ul>

              {/* Lo que el robot dejó escrito, si dejó algo */}
              {rpa.estado.length > 0 && (
                <div className="px-4 py-3 border-t border-slate-100 bg-slate-50 space-y-1">
                  {rpa.estado.map((note) => (
                    <p key={note.name} className="text-xs text-slate-600">
                      <span className="font-medium">{note.name}</span>
                      <span className="text-slate-400">
                        {' · '}
                        {formatTime(note.modifiedAt)}
                      </span>

                      {note.text && (
                        <span className="block text-slate-500 whitespace-pre-wrap break-words">
                          {note.text.slice(0, 300)}
                        </span>
                      )}
                    </p>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>

      </div>
    </div>
  )
}

export default BuzonPanel
