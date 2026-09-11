import { useMemo, useState } from 'react'

import { useCruceSms } from '../hooks/useCruceSms'
import { useWasapiChats } from '../hooks/useWasapiChats'
import {
  DIAS_DE_BASES,
  diasAntes,
  etiquetaOrigen,
} from '../services/cruceSms'
import {
  contarPorDato,
  datoDe,
  etiquetaLinea,
  fechaCorta,
  fechaLegible,
  SIN_DATO,
} from '../services/wasapi'
import type { WasapiChat } from '../services/wasapi'
import type { SendRecord } from '../data/sends'
import { buildXlsxFromRows } from '../services/workbook'
import { saveBlob } from '../services/download'

interface WasapiProps {
  darkMode: boolean
  /** Los envíos de SharePoint, de donde salen las bases del cruce con SMS */
  sends: SendRecord[]
  /** Baja un archivo de SharePoint, para leerle los números */
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>
}

/** Hora local HH:mm de una fecha ISO */
function horaDe(iso: string | null) {
  if (!iso) return ''

  const date = new Date(iso)
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${pad(date.getHours())}:${pad(date.getMinutes())}`
}

/**
 * Si el chat lo **trabajó la operación**, que es lo que se quiere separar del
 * chat que entró y nadie tocó.
 *
 * Lo natural sería mirar el agente asignado, pero en esta cuenta Wasapi
 * devuelve `agent` y `agent_id` **siempre en null**: comprobado tres días
 * seguidos, 0 de 63, 0 de 54 y 0 de 60. Con ese solo criterio la cuenta daría
 * cero todos los días, así que se mira lo que la operación sí deja marcado:
 *
 * - el chat tiene **dato**, o sea que alguien lo movió en el embudo;
 * - o el último mensaje es **de la operación** (`out`), o sea que se contestó.
 *
 * El agente asignado se sigue mirando de primero: el día que Wasapi lo
 * devuelva, esto se afina solo sin tocar nada.
 */
function gestionado(chat: WasapiChat) {
  return (
    chat.agentId != null ||
    Boolean(chat.agent) ||
    chat.stage != null ||
    chat.direction === 'out'
  )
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
function Wasapi({ darkMode, sends, fetchFileBuffer }: WasapiProps) {
  const wasapi = useWasapiChats()

  /**
   * El cruce con las bases de SMS.
   *
   * Las dos líneas se usan también para otras cosas, así que el total del día
   * no es lo que dejó la campaña. El cruce dice qué chat trae un número al que
   * de verdad se le mandó un SMS.
   */
  const cruce = useCruceSms(wasapi.date, sends, fetchFileBuffer)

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

  /**
   * Origen marcado: `sms` es el chat cuyo número está en una base de SMS,
   * `otro` el que no. Vacío = los dos, que es el total de siempre.
   */
  const [origen, setOrigen] = useState<string[]>([])

/** Gestión: `si` es el chat que la operación trabajó, `no` el que no */
  const [gestion, setGestion] = useState<string[]>([])

  const [busqueda, setBusqueda] = useState('')

  const chats = useMemo(() => wasapi.day?.chats ?? [], [wasapi.day])

  /**
   * Lo que pide cada filtro, por separado.
   *
   * Van sueltas y no en una sola condición porque el contador de cada filtro se
   * cuenta **sin la suya**: ver `salvo`.
   */
  const condiciones = useMemo(() => {
    const texto = busqueda.trim().toLowerCase()
    const digitos = texto.replace(/\D/g, '')

    return {
      dato: (chat: WasapiChat) =>
        datos.length === 0 || datos.includes(datoDe(chat)),

      campana: (chat: WasapiChat) =>
        campanas.length === 0 || campanas.includes(chat.line ?? SIN_LINEA),

      estado: (chat: WasapiChat) =>
        estados.length === 0 || estados.includes(chat.status ?? ''),

      origen: (chat: WasapiChat) =>
        origen.length === 0 ||
        origen.includes(cruce.origenes.has(chat.phone) ? 'sms' : 'otro'),

      gestion: (chat: WasapiChat) =>
        gestion.length === 0 || gestion.includes(gestionado(chat) ? 'si' : 'no'),

      // El número se busca solo si lo escrito trae dígitos: `includes('')` es
      // cierto siempre, y hacía que buscar un nombre no filtrara nada
      busqueda: (chat: WasapiChat) =>
        texto === '' ||
        chat.name.toLowerCase().includes(texto) ||
        (digitos !== '' && chat.phone.includes(digitos)) ||
        chat.message.toLowerCase().includes(texto),
    }
  }, [datos, campanas, estados, origen, gestion, cruce.origenes, busqueda])

  type Filtro = keyof typeof condiciones

  /**
   * Los chats que pasan todos los filtros **menos uno**.
   *
   * Es lo que se cuenta en los botones de ese filtro, y es lo que hace que los
   * números signifiquen algo al ir marcando: con «RECU» y «Del SMS» puestos,
   * los datos dicen en cuántos se reparten esos siete, no lo que trajo el día.
   *
   * Se deja fuera la condición del propio filtro porque si no, sus botones sin
   * marcar quedarían todos en cero —nada puede ser «Efectivo» y «Contacto» a la
   * vez— y no se podría añadir un segundo dato a lo ya marcado.
   */
  const salvo = useMemo(() => {
    const claves = Object.keys(condiciones) as Filtro[]
    const sets = {} as Record<Filtro, WasapiChat[]>

    for (const clave of claves) {
      sets[clave] = chats.filter((chat) =>
        claves.every((otra) => otra === clave || condiciones[otra](chat)),
      )
    }

    return sets
  }, [chats, condiciones])

  const filtrados = useMemo(
    () =>
      chats.filter((chat) =>
        Object.values(condiciones).every((cumple) => cumple(chat)),
      ),
    [chats, condiciones],
  )

  /** Cuántos hay de cada dato, con los demás filtros ya puestos */
  const cuenta = useMemo(() => contarPorDato(salvo.dato), [salvo])

  /**
   * Los datos que se ofrecen: las etapas del embudo más «En blanco».
   *
   * Se agrega cualquier etapa que aparezca en los chats y no esté en el embudo:
   * pasa cuando alguien renombra una etapa y quedan chats con la anterior.
   *
   * La lista sale del **día entero** y no de lo filtrado: un botón no puede
   * desaparecer al marcar otro filtro, o el que quedara en cero ya no se podría
   * ni marcar ni desmarcar. Lo que se mueve es el número, no cuáles hay.
   */
  const opciones = useMemo(() => {
    const lista = [...(wasapi.day?.stages ?? [])]

    for (const chat of chats) {
      const dato = datoDe(chat)

      if (dato !== SIN_DATO && !lista.includes(dato)) lista.push(dato)
    }

    return [...lista, SIN_DATO]
  }, [wasapi.day, chats])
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

  const toggleOrigen = (valor: string) => {
    setOrigen((previous) =>
      previous.includes(valor)
        ? previous.filter((item) => item !== valor)
        : [...previous, valor],
    )
  }

  const toggleGestion = (valor: string) => {
    setGestion((previous) =>
      previous.includes(valor)
        ? previous.filter((item) => item !== valor)
        : [...previous, valor],
    )
  }

  const toggleEstado = (estado: string) => {
    setEstados((previous) =>
      previous.includes(estado)
        ? previous.filter((item) => item !== estado)
        : [...previous, estado],
    )
  }

  /**
   * Cuántos hay de cada estado, en el orden en que se trabajan.
   *
   * Cuáles se ofrecen sale del día entero; el número, de lo que dejan pasar los
   * demás filtros.
   */
  const porEstado = useMemo(() => {
    return (['open', 'hold', 'closed'] as const)
      .filter((estado) => chats.some((chat) => chat.status === estado))
      .map((estado) => ({
        estado,
        total: salvo.estado.filter((chat) => chat.status === estado).length,
      }))
  }, [chats, salvo])

  /** El primer día cuyas bases de SMS cuentan para los chats de este día */
  const desde = diasAntes(wasapi.date, DIAS_DE_BASES)

  /**
   * El cruce en números: cuántos chats del día traen un número al que se le
   * mandó un SMS, y cuántos de esos pasaron por agente.
   *
   * Es lo que el total del día no dice: por esas dos líneas entra también lo
   * que no es de la campaña, y todo termina sumando en el mismo montón.
   */
  const delDia = useMemo(() => {
    const deSms = chats.filter((chat) => cruce.origenes.has(chat.phone))

    return {
      sms: deSms.length,
      /** Los del SMS que la operación trabajó: la cuenta que se busca */
      smsGestionados: deSms.filter(gestionado).length,
      /** Con agente de verdad, para saber si Wasapi lo está devolviendo */
      conAgente: chats.filter((chat) => chat.agentId != null || chat.agent)
        .length,
    }
  }, [chats, cruce.origenes])

  /**
   * Lo que va en los botones de Origen y de Gestión, ya con los demás puestos.
   *
   * La tarjeta de arriba usa `delDia` y no esto: es la foto del día —cuánto de
   * lo que entró por esas dos líneas es de la campaña— y si se moviera al
   * marcar un filtro dejaría de poder leerse como tal.
   */
  const resumen = useMemo(() => {
    const deSms = salvo.origen.filter((chat) => cruce.origenes.has(chat.phone))

    return {
      sms: deSms.length,
      otro: salvo.origen.length - deSms.length,
      gestionados: salvo.gestion.filter(gestionado).length,
      sinGestionar: salvo.gestion.filter((chat) => !gestionado(chat)).length,
    }
  }, [salvo, cruce.origenes])

  /** Deja la pantalla en lo que se busca: los del SMS que pasaron por agente */
  const verLoDelCruce = () => {
    setOrigen(['sms'])
    setGestion(['si'])
  }

  /** «SMS Recuperaciones · 02/09», o vacío si el número no salió en ninguna */
  const etiquetaSmsDe = (chat: WasapiChat) => {
    const origen = cruce.origenes.get(chat.phone)

    return origen ? etiquetaOrigen(origen) : ''
  }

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

    // Cuáles se ofrecen sale del día entero, para que ninguna desaparezca al
    // filtrar; el número sale de lo que dejan pasar los demás filtros
    for (const chat of chats) cuentaLineas.set(chat.line ?? SIN_LINEA, 0)

    for (const chat of salvo.campana) {
      const linea = chat.line ?? SIN_LINEA

      cuentaLineas.set(linea, (cuentaLineas.get(linea) ?? 0) + 1)
    }

    return [...cuentaLineas.entries()]
  }, [chats, salvo, wasapi.day])

  const [exportando, setExportando] = useState(false)

  /** Baja lo que se está viendo, con los filtros puestos */
  const exportar = async () => {
    setExportando(true)

    try {
      const filas: unknown[][] = [
        ['Hora', 'Contacto', 'Teléfono', 'Origen', 'Campaña', 'Dato', 'Estado', 'Gestión', 'Agente', 'Último mensaje', 'Etiquetas'],
        ...filtrados.map((chat) => [
          horaDe(chat.updatedAt),
          chat.name,
          chat.phone,
          etiquetaSmsDe(chat),
          chat.line ? etiquetaDe(chat.line) : '',
          datoDe(chat),
          ESTADOS[chat.status ?? ''] ?? chat.status ?? '',
          gestionado(chat) ? 'Gestionado' : 'Sin gestionar',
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
            Los chats de {fechaLegible(wasapi.date)}, de 00:00 a 23:59, con el
            dato con el que quedaron y si vienen de un SMS enviado.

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

      {/* El cruce con los SMS: lo que separa la campaña del resto de lo que
          entra por esas mismas dos líneas */}
      {wasapi.day && (
        <div className="bg-white border border-slate-200 rounded-xl px-5 py-4">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div>
              <h2 className="text-sm font-semibold text-slate-700">
                Cruce con los SMS enviados
              </h2>

              {cruce.status === 'loading' ? (
                <p className="text-sm text-slate-500 mt-1">
                  Leyendo las bases de SMS de SharePoint…
                </p>
              ) : cruce.bases.length === 0 ? (
                <p className="text-sm text-slate-500 mt-1">
                  Entre el {fechaCorta(desde)} y el {fechaCorta(wasapi.date)} no
                  hay bases de SMS en SharePoint, así que no hay con qué cruzar.
                </p>
              ) : (
                <p className="text-sm text-slate-600 mt-1">
                  De los {chats.length} chats del día,{' '}
                  <span className="font-semibold text-slate-900">
                    {delDia.sms}
                  </span>{' '}
                  traen un número al que se le mandó un SMS, y{' '}
                  <span className="font-semibold text-slate-900">
                    {delDia.smsGestionados}
                  </span>{' '}
                  de esos los gestionó la operación.
                </p>
              )}

              {cruce.bases.length > 0 && (
                <p className="text-xs text-slate-400 mt-1">
                  Cruzado contra {cruce.bases.length}{' '}
                  {cruce.bases.length === 1 ? 'base' : 'bases'} de SMS, del{' '}
                  {fechaCorta(desde)} al {fechaCorta(wasapi.date)}.
                </p>
              )}
            </div>

            {/* El atajo a lo que se busca, sin tener que marcar dos filtros */}
            {cruce.status === 'ready' && delDia.smsGestionados > 0 && (
              <button
                onClick={verLoDelCruce}
                className="shrink-0 px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 text-slate-700 bg-white hover:bg-slate-50"
              >
                Ver esos {delDia.smsGestionados}
              </button>
            )}
          </div>

          {/* Sin las bases no se puede decir que no son de la campaña: se
              avisa, en vez de contarlas como si no existieran */}
          {cruce.fallidas.length > 0 && (
            <p className="text-xs text-amber-700 mt-3">
              No se pudieron leer {cruce.fallidas.length} bases, y sus números
              quedaron fuera del cruce:{' '}
              {cruce.fallidas.map((base) => base.name).join(', ')}.
            </p>
          )}

          {/* Sin el agente asignado, «gestionado» es lo más cerca que se puede
              estar de «pasó por agente»: hay que decirlo, no dar la cuenta
              como si Wasapi estuviera diciendo quién lo atendió */}
          {chats.length > 0 && delDia.conAgente === 0 && (
            <p className="text-xs text-slate-400 mt-3">
              Wasapi no está devolviendo el agente de ningún chat de este día,
              así que «gestionado» es el chat que quedó con dato en el embudo o
              al que la operación contestó.
            </p>
          )}

          {cruce.error && (
            <p className="text-xs text-red-700 mt-3">{cruce.error}</p>
          )}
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

          {/* Origen: si al número se le mandó un SMS o entró por su cuenta.
              Sin bases que cruzar no se ofrece: marcaría todo «Otro origen» */}
          {cruce.bases.length > 0 && (
            <div className="flex flex-wrap items-center gap-2 mb-4 pb-4 border-b border-slate-100">
              <span className="text-sm font-semibold text-slate-700 mr-1">
                Origen
              </span>

              {(
                [
                  ['sms', 'Del SMS', resumen.sms],
                  ['otro', 'Otro origen', resumen.otro],
                ] as const
              ).map(([valor, nombre, total]) => {
                const activo = origen.includes(valor)

                return (
                  <button
                    key={valor}
                    onClick={() => toggleOrigen(valor)}
                    className={`px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
                      activo
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {nombre}

                    <span
                      className={`ml-2 text-xs ${
                        activo ? 'text-emerald-100' : 'text-slate-400'
                      }`}
                    >
                      {total}
                    </span>
                  </button>
                )
              })}

              {origen.length > 0 && (
                <button
                  onClick={() => setOrigen([])}
                  className="text-sm font-medium text-slate-500 hover:text-slate-700 hover:underline ml-1"
                >
                  Todos
                </button>
              )}
            </div>
          )}

          {/* Gestión: si la operación trabajó el chat o entró y ahí quedó */}
          <div className="flex flex-wrap items-center gap-2 mb-4 pb-4 border-b border-slate-100">
            <span className="text-sm font-semibold text-slate-700 mr-1">
              Gestión
            </span>

            {(
              [
                ['si', 'Gestionado', resumen.gestionados],
                ['no', 'Sin gestionar', resumen.sinGestionar],
              ] as const
            ).map(([valor, nombre, total]) => {
              const activo = gestion.includes(valor)

              return (
                <button
                  key={valor}
                  onClick={() => toggleGestion(valor)}
                  className={`px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
                    activo
                      ? 'bg-slate-700 text-white border-slate-700'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {nombre}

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

            {gestion.length > 0 && (
              <button
                onClick={() => setGestion([])}
                className="text-sm font-medium text-slate-500 hover:text-slate-700 hover:underline ml-1"
              >
                Todos
              </button>
            )}
          </div>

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

                      {etiquetaSmsDe(chat) && (
                        <span className="block text-xs text-emerald-600">
                          {etiquetaSmsDe(chat)}
                        </span>
                      )}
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
