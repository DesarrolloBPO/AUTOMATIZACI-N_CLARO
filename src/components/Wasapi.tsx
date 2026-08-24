import { useMemo, useState } from 'react'

import { useWasapiChats } from '../hooks/useWasapiChats'
import {
  contarPorDato,
  datoDe,
  etiquetaLinea,
  fechaCorta,
  fechaLegible,
  SIN_DATO,
} from '../services/wasapi'
import type { WasapiChat } from '../services/wasapi'
import { buildXlsxFromRows } from '../services/workbook'
import { saveBlob } from '../services/download'

interface WasapiProps {
  darkMode: boolean
}

/** Hora local HH:mm de una fecha ISO */
function horaDe(iso: string | null) {
  if (!iso) return ''

  const date = new Date(iso)
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${pad(date.getHours())}:${pad(date.getMinutes())}`
}

/** Lo que se muestra cuando no se pudo saber por cuál línea entró el chat */
const SIN_LINEA = 'Sin línea'

/** Cómo se lee el estado del chat, que Wasapi devuelve en inglés */
const ESTADOS: Record<string, string> = {
  open: 'Abierto',
  hold: 'En espera',
  closed: 'Cerrado',
}

/**
 * Color de cada dato. Los que importan van marcados; el resto queda neutro.
 *
 * Las etapas las nombra quien arma el embudo en Wasapi, así que se comparan sin
 * mayúsculas y por lo que contienen: «Venta Cantada» y «venta cantada» son la
 * misma.
 */
function colorDe(dato: string) {
  const texto = dato.toLowerCase()

  if (texto.includes('venta')) return 'bg-green-100 text-green-800 border-green-200'
  if (texto.includes('efectivo')) return 'bg-blue-100 text-blue-800 border-blue-200'
  if (texto.includes('interesad')) return 'bg-amber-100 text-amber-800 border-amber-200'
  if (texto.includes('perdid')) return 'bg-red-100 text-red-700 border-red-200'

  return 'bg-slate-100 text-slate-600 border-slate-200'
}

/**
 * Los chats de Wasapi de un día, cada uno con el dato con el que quedó.
 *
 * El dato es la etapa del embudo —Efectivo, Interesado, Venta Cantada…—, que en
 * el panel solo se ve entrando chat por chat. Aquí sale la lista entera, se
 * filtra por dato y se baja a Excel.
 */
function Wasapi({ darkMode }: WasapiProps) {
  const wasapi = useWasapiChats()

  /** Datos marcados en los filtros. Vacío = todos */
  const [datos, setDatos] = useState<string[]>([])

  /** Campañas marcadas: la línea por la que entró el chat. Vacío = todas */
  const [campanas, setCampanas] = useState<string[]>([])

  /**
   * Estados marcados. Vacío = todos, que es como se lee y como se cuenta.
   *
   * Los abiertos entran igual que los cerrados: un chat abierto también puede
   * tener dato —lo mueven al embudo sin cerrarlo— y dejarlo fuera sería perder
   * gestión del día.
   */
  const [estados, setEstados] = useState<string[]>([])

  const [busqueda, setBusqueda] = useState('')

  const chats = useMemo(() => wasapi.day?.chats ?? [], [wasapi.day])

  const cuenta = useMemo(() => contarPorDato(chats), [chats])

  /**
   * Los datos que se ofrecen: las etapas del embudo más «En blanco».
   *
   * Se agrega cualquier etapa que aparezca en los chats y no esté en el embudo:
   * pasa cuando alguien renombra una etapa y quedan chats con la anterior.
   */
  const opciones = useMemo(() => {
    const lista = [...(wasapi.day?.stages ?? [])]

    for (const dato of cuenta.keys()) {
      if (dato !== SIN_DATO && !lista.includes(dato)) lista.push(dato)
    }

    return [...lista, SIN_DATO]
  }, [wasapi.day, cuenta])

  const filtrados = useMemo(() => {
    const texto = busqueda.trim().toLowerCase()

    return chats.filter((chat) => {
      if (datos.length && !datos.includes(datoDe(chat))) return false

      if (campanas.length && !campanas.includes(chat.line ?? SIN_LINEA)) {
        return false
      }

      if (estados.length && !estados.includes(chat.status ?? '')) return false

      if (!texto) return true

      return (
        chat.name.toLowerCase().includes(texto) ||
        chat.phone.includes(texto.replace(/\D/g, '')) ||
        chat.message.toLowerCase().includes(texto)
      )
    })
  }, [chats, datos, campanas, estados, busqueda])

  const toggleDato = (dato: string) => {
    setDatos((previous) =>
      previous.includes(dato)
        ? previous.filter((item) => item !== dato)
        : [...previous, dato],
    )
  }

  const toggleCampana = (campana: string) => {
    setCampanas((previous) =>
      previous.includes(campana)
        ? previous.filter((item) => item !== campana)
        : [...previous, campana],
    )
  }

  const toggleEstado = (estado: string) => {
    setEstados((previous) =>
      previous.includes(estado)
        ? previous.filter((item) => item !== estado)
        : [...previous, estado],
    )
  }

  /** Cuántos hay de cada estado, en el orden en que se trabajan */
  const porEstado = useMemo(() => {
    return (['open', 'hold', 'closed'] as const)
      .map((estado) => ({
        estado,
        total: chats.filter((chat) => chat.status === estado).length,
      }))
      .filter((item) => item.total > 0)
  }, [chats])

  /**
   * Cómo se escribe cada campaña: «OUT (313 842 4338)».
   *
   * Los chats se agrupan por el nombre de la línea, que es lo que traen; el
   * número sale de la lista de líneas del día.
   */
  const etiquetaDe = useMemo(() => {
    const porNombre = new Map(
      (wasapi.day?.lines ?? []).map((linea) => [linea.name, linea]),
    )

    return (nombre: string) => {
      const linea = porNombre.get(nombre)

      return linea ? etiquetaLinea(linea) : nombre
    }
  }, [wasapi.day])

  /**
   * Las campañas que se ofrecen: **todas las líneas de la cuenta**, tengan
   * chats ese día o no.
   *
   * Van todas porque el número se elige antes de saber qué trajo el día: si
   * solo entró por una, la otra tiene que seguir ahí para poder mirarla y ver
   * que quedó en cero. Van en el orden de la cuenta, que no cambia de un día a
   * otro; «Sin línea» se suma al final solo si aparece.
   *
   * Con una sola línea no se muestra el filtro: no hay nada que elegir.
   */
  const lineas = useMemo(() => {
    const cuentaLineas = new Map<string, number>()

    for (const linea of wasapi.day?.lines ?? []) cuentaLineas.set(linea.name, 0)

    for (const chat of chats) {
      const linea = chat.line ?? SIN_LINEA

      cuentaLineas.set(linea, (cuentaLineas.get(linea) ?? 0) + 1)
    }

    return [...cuentaLineas.entries()]
  }, [chats, wasapi.day])

  const [exportando, setExportando] = useState(false)

  /** Baja lo que se está viendo, con los filtros puestos */
  const exportar = async () => {
    setExportando(true)

    try {
      const filas: unknown[][] = [
        ['Hora', 'Contacto', 'Teléfono', 'Campaña', 'Dato', 'Estado', 'Agente', 'Último mensaje', 'Etiquetas'],
        ...filtrados.map((chat) => [
          horaDe(chat.updatedAt),
          chat.name,
          chat.phone,
          chat.line ? etiquetaDe(chat.line) : '',
          datoDe(chat),
          ESTADOS[chat.status ?? ''] ?? chat.status ?? '',
          chat.agent ?? '',
          chat.message,
          chat.labels.join(', '),
        ]),
      ]

      saveBlob(
        await buildXlsxFromRows(filas, 'Chats'),
        `Wasapi ${wasapi.date}.xlsx`,
      )
    } finally {
      setExportando(false)
    }
  }

  const cargando = wasapi.status === 'loading'

  return (
    <div className="space-y-6">

      {/* Título */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <div className="flex flex-wrap items-center gap-3">
            <h1
              className={`text-2xl font-bold transition-colors ${
                darkMode ? 'text-white' : 'text-slate-900'
              }`}
            >
              Wasapi
            </h1>

            {/* El día que se está viendo, que es de lo que habla todo lo demás */}
            <span
              className={`px-2.5 py-1 text-sm font-semibold rounded-lg border transition-colors ${
                darkMode
                  ? 'bg-slate-800 text-slate-200 border-slate-700'
                  : 'bg-slate-100 text-slate-700 border-slate-200'
              }`}
            >
              {fechaCorta(wasapi.date)}
            </span>
          </div>

          <p
            className={`mt-1 transition-colors ${
              darkMode ? 'text-slate-400' : 'text-slate-500'
            }`}
          >
            Los chats que pasaron a agente {fechaLegible(wasapi.date)}, de 00:00
            a 23:59, con el dato con el que quedaron.

            {wasapi.day && ` Embudo «${wasapi.day.funnel.name}».`}

            {wasapi.lastSync &&
              ` Leído ${wasapi.lastSync.toLocaleTimeString('es-CO')}.`}
          </p>
        </div>

        <div className="shrink-0 flex items-center gap-3">
          <input
            type="date"
            value={wasapi.date}
            onChange={(event) => wasapi.setDate(event.target.value)}
            className="px-3 py-2 text-sm rounded-lg border border-slate-300 text-slate-900 bg-white outline-none focus:ring-2 focus:ring-blue-500"
          />

          <button
            onClick={() => void wasapi.refresh(true)}
            disabled={cargando}
            className={`px-4 py-2 text-sm font-medium rounded-lg border transition-colors disabled:opacity-50 disabled:cursor-not-allowed ${
              darkMode
                ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
                : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
            }`}
          >
            {cargando ? 'Leyendo…' : 'Actualizar'}
          </button>
        </div>
      </div>

      {/* Sin token: no es una falla, es que falta conectarlo */}
      {wasapi.notConfigured && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 px-5 py-4">
          <p className="text-sm text-amber-800">
            {wasapi.error}
          </p>

          <div className="text-sm text-amber-700 mt-2 space-y-2">
            <p>
              En <code>.env</code>, como <code>WASAPI_TOKEN</code>, va una de
              estas dos cosas. Después hay que reiniciar la API.
            </p>

            <p>
              <span className="font-medium">La sesión del panel</span>, que
              sirve ya: con app.wasapi.io abierto, F12 → Application → Cookies →
              app.wasapi.io → <code>auth.token</code>, y se copia el valor
              completo. Vence cada tanto y toca volver a copiarla.
            </p>

            <p>
              <span className="font-medium">La llave de API</span>, que no
              vence: se genera en api-docs.wasapi.io con «Get API Key», que
              manda un enlace al correo de la cuenta de Wasapi. Es la buena si
              se puede llegar a ese correo.
            </p>
          </div>
        </div>
      )}

      {/* Falló la lectura */}
      {wasapi.status === 'error' && !wasapi.notConfigured && (
        <div className="rounded-xl border border-red-200 bg-red-50 px-5 py-3">
          <p className="text-sm text-red-700">{wasapi.error}</p>
        </div>
      )}

      {/* El día trajo más de lo que se puede leer de una */}
      {wasapi.day?.truncated && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 px-5 py-3">
          <p className="text-sm text-amber-800">
            El día tiene más chats de los que se leen de una vez. Se muestran
            los más recientes.
          </p>
        </div>
      )}

      {/* Quedaron chats sin comprobar contra el embudo */}
      {(wasapi.day?.pending ?? 0) > 0 && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 px-5 py-3">
          <p className="text-sm text-amber-800">
            {wasapi.day?.pending} chats quedaron sin comprobar contra el embudo
            y pueden aparecer en blanco sin estarlo.
          </p>
        </div>
      )}

      {/* Filtros por dato, con lo que hay de cada uno */}
      {wasapi.day && (
        <div className="bg-white border border-slate-200 rounded-xl px-5 py-4">
          {/* Campaña: por cuál de las dos líneas entró el chat */}
          {lineas.length > 1 && (
            <div className="flex flex-wrap items-center gap-2 mb-4 pb-4 border-b border-slate-100">
              <span className="text-sm font-semibold text-slate-700 mr-1">
                Campaña
              </span>

              {lineas.map(([linea, total]) => {
                const activo = campanas.includes(linea)

                return (
                  <button
                    key={linea}
                    onClick={() => toggleCampana(linea)}
                    className={`px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
                      activo
                        ? 'bg-slate-700 text-white border-slate-700'
                        : total === 0
                          ? // Ese día no entró nada por ahí: se ofrece igual,
                            // pero apagada para que se note de una
                            'bg-white text-slate-400 border-slate-200 hover:bg-slate-50'
                          : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {etiquetaDe(linea)}

                    <span
                      className={`ml-2 text-xs ${
                        activo ? 'text-slate-300' : 'text-slate-400'
                      }`}
                    >
                      {total}
                    </span>
                  </button>
                )
              })}

              {campanas.length > 0 && (
                <button
                  onClick={() => setCampanas([])}
                  className="text-sm font-medium text-slate-500 hover:text-slate-700 hover:underline ml-1"
                >
                  Todas
                </button>
              )}
            </div>
          )}

          {/* Estado: los abiertos cuentan igual que los cerrados */}
          {porEstado.length > 1 && (
            <div className="flex flex-wrap items-center gap-2 mb-4 pb-4 border-b border-slate-100">
              <span className="text-sm font-semibold text-slate-700 mr-1">
                Estado
              </span>

              {porEstado.map(({ estado, total }) => {
                const activo = estados.includes(estado)

                return (
                  <button
                    key={estado}
                    onClick={() => toggleEstado(estado)}
                    className={`px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
                      activo
                        ? 'bg-slate-700 text-white border-slate-700'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {ESTADOS[estado]}

                    <span
                      className={`ml-2 text-xs ${
                        activo ? 'text-slate-300' : 'text-slate-400'
                      }`}
                    >
                      {total}
                    </span>
                  </button>
                )
              })}

              {estados.length > 0 && (
                <button
                  onClick={() => setEstados([])}
                  className="text-sm font-medium text-slate-500 hover:text-slate-700 hover:underline ml-1"
                >
                  Todos
                </button>
              )}
            </div>
          )}

          <div className="flex flex-wrap items-center gap-2">
            <span className="text-sm font-semibold text-slate-700 mr-1">
              Dato
            </span>

            {opciones.map((dato) => {
              const activo = datos.includes(dato)

              return (
                <button
                  key={dato}
                  onClick={() => toggleDato(dato)}
                  className={`px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
                    activo
                      ? 'bg-blue-700 text-white border-blue-700'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {dato}

                  <span
                    className={`ml-2 text-xs ${
                      activo ? 'text-blue-100' : 'text-slate-400'
                    }`}
                  >
                    {cuenta.get(dato) ?? 0}
                  </span>
                </button>
              )
            })}

            {datos.length > 0 && (
              <button
                onClick={() => setDatos([])}
                className="text-sm font-medium text-slate-500 hover:text-slate-700 hover:underline ml-1"
              >
                Quitar filtros
              </button>
            )}
          </div>

          <div className="mt-4 flex flex-wrap items-center gap-3">
            <input
              type="search"
              value={busqueda}
              onChange={(event) => setBusqueda(event.target.value)}
              placeholder="Buscar por nombre, teléfono o mensaje"
              className="flex-1 min-w-64 border border-slate-300 rounded-lg px-3 py-2 text-sm text-slate-900 bg-white outline-none focus:ring-2 focus:ring-blue-500"
            />

            <span className="text-sm text-slate-500">
              {filtrados.length === chats.length
                ? `${chats.length} chats`
                : `${filtrados.length} de ${chats.length} chats`}
            </span>

            <button
              onClick={() => void exportar()}
              disabled={exportando || filtrados.length === 0}
              className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50 disabled:cursor-not-allowed"
            >
              {exportando ? 'Armando…' : 'Descargar Excel'}
            </button>
          </div>
        </div>
      )}

      {/* La lista */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {cargando && chats.length === 0 ? (
          <p className="px-5 py-8 text-sm text-slate-500 text-center">
            Leyendo los chats del día y su dato en el embudo…
          </p>
        ) : filtrados.length === 0 ? (
          <p className="px-5 py-8 text-sm text-slate-500 text-center">
            {chats.length === 0
              ? `El ${fechaCorta(wasapi.date)} no hubo chats.`
              : 'Ningún chat con esos filtros.'}
          </p>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 border-b border-slate-200">
                <tr className="text-left text-slate-600">
                  <th className="px-4 py-3 font-medium">Hora</th>
                  <th className="px-4 py-3 font-medium">Contacto</th>
                  <th className="px-4 py-3 font-medium">Teléfono</th>
                  <th className="px-4 py-3 font-medium">Campaña</th>
                  <th className="px-4 py-3 font-medium">Dato</th>
                  <th className="px-4 py-3 font-medium">Estado</th>
                  <th className="px-4 py-3 font-medium">Agente</th>
                  <th className="px-4 py-3 font-medium">Último mensaje</th>
                </tr>
              </thead>

              <tbody className="divide-y divide-slate-100">
                {filtrados.map((chat: WasapiChat, index) => (
                  <tr
                    key={chat.id || chat.phone || index}
                    className="hover:bg-slate-50"
                  >
                    <td className="px-4 py-3 text-slate-500 whitespace-nowrap">
                      {horaDe(chat.updatedAt)}
                    </td>

                    <td className="px-4 py-3 text-slate-800 font-medium">
                      {chat.name}

                      {chat.labels.length > 0 && (
                        <span className="block text-xs font-normal text-slate-400">
                          {chat.labels.join(' · ')}
                        </span>
                      )}
                    </td>

                    <td className="px-4 py-3 text-slate-600 whitespace-nowrap">
                      {chat.phone}
                    </td>

                    <td className="px-4 py-3 text-slate-600 whitespace-nowrap">
                      {chat.line ? etiquetaDe(chat.line) : '—'}
                    </td>

                    <td className="px-4 py-3">
                      <span
                        className={`inline-block px-2 py-0.5 text-xs font-medium rounded border ${colorDe(
                          datoDe(chat),
                        )}`}
                      >
                        {datoDe(chat)}
                      </span>
                    </td>

                    <td className="px-4 py-3 text-slate-600 whitespace-nowrap">
                      {ESTADOS[chat.status ?? ''] ?? chat.status ?? ''}
                    </td>

                    <td className="px-4 py-3 text-slate-600">
                      {chat.agent ?? '—'}
                    </td>

                    <td className="px-4 py-3 text-slate-500 max-w-md truncate">
                      {chat.direction === 'out' && (
                        <span className="text-slate-400">Tú: </span>
                      )}

                      {chat.message}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

    </div>
  )
}

export default Wasapi
