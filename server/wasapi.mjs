/**
 * Cliente de Wasapi, el panel por el que la operación atiende los WhatsApp.
 *
 * De aquí salen los **chats del día con su dato**: quién quedó como Efectivo,
 * quién como Interesado, quién como Venta Cantada, y quién sin nada. Es lo que
 * hasta ahora tocaba ir mirando chat por chat en el panel.
 *
 * ## Qué es el «dato»
 *
 * La etapa del **embudo**. Wasapi tiene un tablero tipo kanban por línea de
 * WhatsApp —en esta cuenta, «Embudo claro»— con una columna por etapa:
 *
 *     Contacto · Efectivo · util · Interesado · Venta Cantada · Cierre perdido
 *
 * Cuando el asesor arrastra el chat a una columna, esa etapa es la que sale en
 * el panel encima del nombre del contacto. Un chat que nadie movió no está en
 * el embudo: ese es el que aquí queda «en blanco».
 *
 * No confundirlo con las **etiquetas**, que son otra cosa y conviven con esto
 * (Cliente, Comercial, Seguimiento, …). Van aparte en la respuesta.
 *
 * ## Las dos líneas
 *
 * La cuenta tiene **dos números** de WhatsApp y cada uno es una campaña
 * distinta —OUT y Recuperaciones—, igual que las carpetas de SharePoint. La
 * conversación dice de cuál salió en `from_id`, que es el id de la línea, así
 * que se lee la lista de líneas (`GET /v1/whatsapp-numbers`) para ponerle
 * nombre a cada una y poder filtrar por campaña.
 *
 * Cómo se llama cada una lo dice `WASAPI_LINES`: en Wasapi las dos se llaman
 * igual («Global Net Solutions»), así que por el nombre no se distinguen. Se
 * emparejan por el número.
 *
 * El embudo, en cambio, es uno solo para las dos: hoy existe «Embudo claro»,
 * colgado de una de las dos líneas, pero se le mueven contactos de las dos
 * —comprobado con los chats de un día—. Así que el dato no depende de por
 * cuál número entró el chat, sino de si alguien lo movió en el tablero.
 *
 * ## De dónde sale
 *
 * Del API pública de Wasapi (`api-ws.wasapi.io`), con dos llamadas:
 *
 * ```
 * GET /api/v1/conversations?dates=YYYY-MM-DD,YYYY-MM-DD&per_page=50&cursor=…
 *     → los chats del día, con contacto, último mensaje, estado y etiquetas
 *
 *     Ojo: ese rango es de **días de UTC**, y las horas también vienen en UTC.
 *     El día de la operación no es ese: acá se pide el rango de UTC que lo
 *     cubre y se descarta lo que caiga fuera. Ver `TIMEZONE`.
 *
 * GET /api/v1/funnels
 *     → los embudos con sus etapas
 * ```
 *
 * Ninguna de las dos dice en qué etapa está cada chat. Para eso hay dos
 * caminos y se usan los dos, en este orden:
 *
 * 1. **El tablero entero de una sola llamada**, que es lo que pide el propio
 *    panel: `GET /api/v3/funnel/{uuid}/stages?perPage=…`. Devuelve cada etapa
 *    con sus leads, y con eso se arma el mapa teléfono → etapa de un tirón.
 *    Es un endpoint interno: si el token no lo acepta, o Wasapi lo cambia, se
 *    cae solo al siguiente camino sin romper nada.
 * 2. **Uno por uno**, con el endpoint documentado
 *    `GET /api/v1/funnels/contacts/search?phone=…`, para los chats que el
 *    tablero no cubrió. Es exacto pero cuesta una llamada por contacto, así
 *    que va de a pocos y con tope.
 *
 * ## Cómo se autentica
 *
 * Con un `Bearer` en `WASAPI_TOKEN`, que puede ser una de dos cosas:
 *
 * - **La llave de API** de api-docs.wasapi.io («Get API Key»). Es la buena: no
 *   vence. Pero se genera mandando un enlace al correo de la cuenta de Wasapi,
 *   así que hace falta que quien lo reciba la saque y la pase.
 * - **La sesión del panel**, copiada de la cookie `auth.token` de
 *   app.wasapi.io, como se hace con RealBot. Sirve sin depender del correo de
 *   nadie, pero vence: cuando lo haga, el módulo lo dice con todas sus letras y
 *   hay que volver a copiarla.
 *
 * Las dos van al mismo sitio y con la misma cabecera, así que el código es el
 * mismo; lo único que cambia es cuánto dura. Solo lo lee el servidor: da acceso
 * a toda la cuenta de Wasapi, así que no puede estar en el navegador.
 */

const API_BASE = process.env.WASAPI_API_URL ?? 'https://api-ws.wasapi.io/api'

/**
 * La zona en la que la operación cuenta los días.
 *
 * Hace falta porque Wasapi guarda las horas en UTC **y filtra por día de UTC**:
 * pedirle el 20/08 devuelve desde las 7 de la noche del 19 en Colombia, y deja
 * fuera lo que entre después de las 7 de la noche del 20. Por eso salían chats
 * de la noche anterior en el día de hoy.
 *
 * Aquí el día es el de la operación, de 00:00 a 23:59 de Bogotá. El rango se
 * traduce a días de UTC para pedirlo, y lo que llega se vuelve a comprobar uno
 * por uno con la hora real: lo de la noche anterior se cae.
 */
const TIMEZONE = process.env.WASAPI_TIMEZONE ?? 'America/Bogota'

/**
 * El token, venga como venga.
 *
 * Hay dos formas de conseguirlo y las dos terminan siendo el mismo `Bearer`:
 *
 * - La **llave de API** de api-docs.wasapi.io, que no vence. Llega pelada.
 * - La **sesión del panel**, copiada de la cookie `auth.token` de
 *   app.wasapi.io. Es lo que se hace cuando no se puede recibir el correo con
 *   el que se genera la llave. El navegador la guarda con el `Bearer ` puesto
 *   y codificada para URL (`Bearer%20eyJ…`), y a veces envuelta en un JSON.
 *
 * Se acepta cualquiera de las tres formas para que nadie tenga que andar
 * limpiando a mano lo que copió.
 */
function readToken(raw) {
  let value = raw?.trim()

  if (!value) return undefined

  // Lo copiado de una cookie viene codificado: `Bearer%20eyJ…`
  if (value.includes('%')) {
    try {
      value = decodeURIComponent(value)
    } catch {
      // Venía con un % suelto, no codificado: se deja como está
    }
  }

  // Algunas versiones del panel guardan la sesión como JSON
  if (value.startsWith('{')) {
    try {
      const json = JSON.parse(value)

      value = json.token ?? json.access_token ?? json.accessToken ?? value
    } catch {
      // No era JSON: se deja como está
    }
  }

  // El `Bearer ` lo pone la petición, no puede ir dos veces
  return value.replace(/^bearer\s+/i, '').trim()
}

const TOKEN = readToken(process.env.WASAPI_TOKEN)

/**
 * Cuál embudo se lee: su uuid o su nombre. Vacío = el principal de la cuenta,
 * que es el que Wasapi marca con `mark_as_main`.
 */
const FUNNEL = process.env.WASAPI_FUNNEL?.trim()

/**
 * Cómo se llama cada línea en la operación, emparejada por su número:
 *
 *     WASAPI_LINES=OUT:573138424338,RECU:573102510887
 *
 * Hace falta porque en Wasapi las dos líneas se llaman igual y por el nombre no
 * hay manera de saber cuál es cuál. Lo que no esté aquí se queda con el nombre
 * que le ponga Wasapi, o con el número pelado.
 */
function readLines(raw) {
  const lines = new Map()

  for (const parte of (raw ?? '').split(',')) {
    const corte = parte.indexOf(':')

    if (corte < 1) continue

    const etiqueta = parte.slice(0, corte).trim()
    const numero = normalizePhone(parte.slice(corte + 1))

    if (etiqueta && numero) lines.set(numero, etiqueta)
  }

  return lines
}

const LINES = readLines(process.env.WASAPI_LINES)

/** Tope de chats que se traen de un día, por si algo se desmadra */
const MAX_CHATS = Number(process.env.WASAPI_MAX_CHATS ?? 500)

/**
 * Cuántos contactos se buscan uno por uno cuando el tablero no los cubrió.
 *
 * Cada uno es una llamada al API. Con el tablero funcionando esto casi no se
 * usa; sin él, es el único camino, y más de esto es esperar demasiado.
 */
const MAX_BUSQUEDAS = Number(process.env.WASAPI_MAX_LOOKUPS ?? 120)

/** Búsquedas individuales a la vez. Wasapi no publica su límite: se va suave */
const MAX_PARALELO = 4

/**
 * Hoy en la zona de la operación, en yyyy-mm-dd.
 *
 * Es lo que se asume cuando nadie pide un día. No sirve la fecha del servidor:
 * si corre en UTC, después de las 7 de la noche ya estaría en el día siguiente.
 */
export function wasapiToday() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: TIMEZONE,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(new Date())
}

export function checkWasapiConfig() {
  return TOKEN ? [] : ['WASAPI_TOKEN']
}

function noConfigurado() {
  const error = new Error(
    'Falta WASAPI_TOKEN en el .env: sin él no se pueden leer los chats de ' +
      'Wasapi ni el dato de cada uno.',
  )
  error.status = 503

  return error
}

async function wasapiJson(path) {
  if (!TOKEN) throw noConfigurado()

  const response = await fetch(`${API_BASE}${path}`, {
    headers: {
      Authorization: `Bearer ${TOKEN}`,
      Accept: 'application/json',
    },
  })

  if (!response.ok) {
    const body = await response.json().catch(() => null)

    const error = new Error(
      response.status === 401 || response.status === 403
        ? 'Wasapi rechazó el token (WASAPI_TOKEN). Si es la sesión copiada ' +
          'del panel, ya venció: hay que volver a copiarla de la cookie ' +
          '`auth.token` de app.wasapi.io. Si es la llave de API, puede estar ' +
          'mal copiada o sin permiso para esta cuenta.'
        : (body?.message ??
          body?.error ??
          `Wasapi respondió ${response.status}.`),
    )
    error.status = response.status === 401 ? 502 : response.status

    throw error
  }

  return response.json()
}

/** Solo los dígitos, sin el 57 del país: así se comparan aquí los teléfonos */
function normalizePhone(value) {
  const digits = String(value ?? '').replace(/\D/g, '')

  return digits.length > 10 && digits.startsWith('57')
    ? digits.slice(-10)
    : digits
}

/**
 * Cuánto va la zona de la operación por delante de UTC, en minutos.
 *
 * En Bogotá son -300 y no cambian nunca —Colombia no mueve la hora—, pero se
 * calcula igual para que ponerle otra zona funcione sin tocar nada más.
 */
function offsetMinutos(instante) {
  const partes = new Intl.DateTimeFormat('en-US', {
    timeZone: TIMEZONE,
    hour12: false,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  }).formatToParts(instante)

  const campo = {}

  for (const parte of partes) campo[parte.type] = parte.value

  const local = Date.UTC(
    Number(campo.year),
    Number(campo.month) - 1,
    Number(campo.day),
    // Con `hour12: false` la medianoche sale como 24 en algunas versiones
    Number(campo.hour) % 24,
    Number(campo.minute),
    Number(campo.second),
  )

  return Math.round((local - instante.getTime()) / 60_000)
}

/**
 * Los dos extremos de un día de la operación, como instantes de verdad.
 *
 * El 20/08 en Bogotá empieza el 20 a las 05:00 UTC y termina el 21 a las 04:59
 * UTC. `date` va en yyyy-mm-dd.
 */
function rangoDelDia(date) {
  // El desfase se mira al mediodía: nunca cae en un cambio de hora
  const offset = offsetMinutos(new Date(`${date}T12:00:00Z`))

  const inicio = Date.parse(`${date}T00:00:00Z`) - offset * 60_000

  return { inicio, fin: inicio + 86_400_000 - 1 }
}

/** El día de UTC de un instante, que es como Wasapi filtra: yyyy-mm-dd */
function diaUtc(instante) {
  return new Date(instante).toISOString().slice(0, 10)
}

/** El número por grupos, como se lee de corrido: 313 842 4338 */
function formatPhone(digits) {
  return digits.length === 10
    ? `${digits.slice(0, 3)} ${digits.slice(3, 6)} ${digits.slice(6)}`
    : digits
}

/** Ejecuta las tareas de a pocas, para no atropellar al API */
async function runPooled(items, worker, size) {
  const results = new Array(items.length)
  let next = 0

  async function consume() {
    while (next < items.length) {
      const index = next++

      results[index] = await worker(items[index]).catch(() => null)
    }
  }

  await Promise.all(
    Array.from({ length: Math.min(size, items.length) }, consume),
  )

  return results
}

/**
 * Cuánto valen las cosas de la cuenta que casi nunca cambian: el embudo con sus
 * etapas y las líneas de WhatsApp.
 *
 * Se guardan porque se consultan en cada lectura del día y ahora la pantalla
 * lee sola cada pocos segundos. Pero caducan: si alguien agrega una etapa al
 * tablero o una línea a la cuenta, tiene que verse sin reiniciar la API.
 */
const CUENTA_CACHE_MS = Number(process.env.WASAPI_ACCOUNT_CACHE_MS ?? 600_000)

/** El embudo que se lee y sus etapas */
let embudoCache = null

async function getFunnel() {
  if (embudoCache && Date.now() - embudoCache.at < CUENTA_CACHE_MS) {
    return embudoCache.valor
  }

  const body = await wasapiJson('/v1/funnels')
  const funnels = body.data ?? []

  if (funnels.length === 0) {
    const error = new Error('La cuenta de Wasapi no tiene embudos creados.')
    error.status = 502

    throw error
  }

  const elegido =
    (FUNNEL &&
      funnels.find(
        (funnel) =>
          funnel.uuid === FUNNEL ||
          funnel.name?.toLowerCase() === FUNNEL.toLowerCase(),
      )) ||
    funnels.find((funnel) => funnel.mark_as_main) ||
    funnels[0]

  embudoCache = {
    at: Date.now(),
    valor: {
      uuid: elegido.uuid,
      name: elegido.name,
      /** De qué línea cuelga el embudo. No limita: se le mueven las dos */
      lineId: elegido.whatsapp_number_id ?? null,
      stages: (elegido.stages ?? [])
        .slice()
        .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
        .map((stage) => stage.name),
    },
  }

  return embudoCache.valor
}

/**
 * Las líneas de WhatsApp de la cuenta, por id.
 *
 * Es lo que convierte el `from_id` de cada conversación en «OUT» o «RECU». Si
 * la lectura falla —un token que no alcance para este endpoint, por ejemplo—
 * devuelve null y los chats salen sin línea, que es peor pero no rompe nada.
 */
let lineasCache = null

async function getLines() {
  if (lineasCache && Date.now() - lineasCache.at < CUENTA_CACHE_MS) {
    return lineasCache.valor
  }

  try {
    const body = await wasapiJson('/v1/whatsapp-numbers')

    const lineas = (body.data ?? []).map((linea) => {
      const numero = normalizePhone(linea.phone_number)

      return {
        id: linea.id,
        phone: numero,
        /** Como la llama la operación; si no está en WASAPI_LINES, la que traiga */
        name:
          LINES.get(numero) ??
          linea.display_name ??
          linea.phone_number ??
          String(linea.id),
      }
    })

    /**
     * Dos líneas con el mismo nombre serían la misma en los filtros.
     *
     * Y es lo que pasa mientras no esté puesto `WASAPI_LINES`: en esta cuenta
     * las dos se llaman «Global Net Solutions», así que las campañas se
     * juntarían en una sola y el filtro no serviría de nada. Al repetido se le
     * deja el número, que es lo único que las distingue, y encima se lee mejor
     * que un nombre igual al de la otra.
     */
    const repetidos = new Set(
      lineas
        .map((linea) => linea.name)
        .filter((name, index, todas) => todas.indexOf(name) !== index),
    )

    for (const linea of lineas) {
      if (repetidos.has(linea.name)) linea.name = formatPhone(linea.phone)
    }

    lineasCache = {
      at: Date.now(),
      valor: new Map(lineas.map((linea) => [linea.id, linea])),
    }

    return lineasCache.valor
  } catch (cause) {
    console.warn(
      `[wasapi] No se pudieron leer las líneas de WhatsApp (${cause.message}).` +
        ' Los chats van a salir sin campaña.',
    )

    return null
  }
}

/**
 * El tablero completo: teléfono → etapa, de una sola llamada.
 *
 * Es el endpoint que usa el panel, no el documentado. Si el token no lo acepta
 * devuelve null y el que llama se arregla buscando uno por uno.
 */
async function getBoardStages(funnelUuid) {
  try {
    const body = await wasapiJson(
      `/v3/funnel/${encodeURIComponent(funnelUuid)}/stages?perPage=200`,
    )

    const porTelefono = new Map()
    const porUuid = new Map()

    /** Etapas que traen más leads de los que cupieron en la página */
    const incompletas = []

    for (const stage of body.data ?? []) {
      const leads = Array.isArray(stage.contacts)
        ? stage.contacts
        : (stage.contacts?.data ?? [])

      for (const lead of leads) {
        const contact = lead.contact ?? {}
        const telefono = normalizePhone(
          `${contact.country_code ?? ''}${contact.phone ?? ''}`,
        )

        if (telefono) porTelefono.set(telefono, stage.name)
        if (contact.uuid) porUuid.set(contact.uuid, stage.name)
      }

      const total = stage.pagination?.total ?? leads.length

      if (total > leads.length) incompletas.push(stage.name)
    }

    if (incompletas.length) {
      console.warn(
        `[wasapi] El tablero trajo solo una página de ${incompletas.join(', ')};` +
          ' los que falten se buscan uno por uno.',
      )
    }

    return { porTelefono, porUuid }
  } catch (cause) {
    console.warn(
      `[wasapi] No se pudo leer el tablero del embudo (${cause.message}).` +
        ' Se busca contacto por contacto.',
    )

    return null
  }
}

/**
 * Cuánto vale lo que se buscó de un contacto.
 *
 * Se guarda lo que responda —incluido «no está en el embudo»— porque esto
 * cuesta una llamada por contacto. Pero **caduca**: la pantalla ahora se
 * refresca sola cada pocos segundos, y sin caducidad un chat que quedó en
 * blanco a las 8 seguiría en blanco toda la mañana aunque el asesor lo hubiera
 * movido, que es justo lo que se quiere ver.
 *
 * Dos minutos alcanzan para que un refresco no dispare cien búsquedas y son
 * poco para que alguien note el retraso. Al que sí esté en el embudo lo cubre
 * el tablero, que se lee entero en cada lectura y no se guarda.
 */
const ETAPA_CACHE_MS = Number(process.env.WASAPI_STAGE_CACHE_MS ?? 120_000)

/** La etapa de un contacto, preguntando por él solo. Vale `ETAPA_CACHE_MS` */
const etapaCache = new Map()

async function buscarEtapa(telefono) {
  const guardada = etapaCache.get(telefono)

  if (guardada && Date.now() - guardada.at < ETAPA_CACHE_MS) {
    return guardada.etapa
  }

  const body = await wasapiJson(
    `/v1/funnels/contacts/search?phone=${encodeURIComponent(telefono)}`,
  ).catch(() => null)

  const etapa = body?.data?.stage?.name ?? null

  etapaCache.set(telefono, { at: Date.now(), etapa })

  return etapa
}

/**
 * Los chats de un día de la operación, tal cual los devuelve Wasapi.
 *
 * Wasapi solo sabe filtrar por día de UTC, así que se le piden los días de UTC
 * que tocan el día de acá —dos, con Bogotá— y después se descarta lo que caiga
 * fuera: la noche anterior y la madrugada siguiente.
 */
async function listConversations(date) {
  const { inicio, fin } = rangoDelDia(date)

  const crudos = []

  let cursor = null
  let truncated = false

  for (;;) {
    const params = new URLSearchParams({
      dates: `${diaUtc(inicio)},${diaUtc(fin)}`,
      per_page: '50',
      all_agents: 'true',
      order_conversations: '0',
    })

    if (cursor) params.set('cursor', cursor)

    const body = await wasapiJson(`/v1/conversations?${params}`)

    crudos.push(...(body.data ?? []))

    cursor = body.pagination?.next_cursor ?? body.next_cursor ?? null

    const hay = body.pagination?.has_more ?? body.has_more ?? false

    if (crudos.length >= MAX_CHATS) {
      truncated = Boolean(hay && cursor)
      break
    }

    if (!hay || !cursor) break
  }

  /**
   * El día es el de la operación, no el de UTC. Se mira por cuándo **entró** el
   * chat, que es por lo que Wasapi arma la lista y el orden en que se ve.
   */
  const chats = crudos.filter((chat) => {
    const entro = Date.parse(chat.created_at ?? '')

    // Sin hora legible no hay con qué descartarlo: se deja, que es lo prudente
    return Number.isNaN(entro) || (entro >= inicio && entro <= fin)
  })

  return { chats, truncated }
}

/** El nombre con el que se ve el contacto, con lo que haya */
function nombreDe(chat) {
  const nombre = [chat.contact_first_name, chat.contact_last_name]
    .filter(Boolean)
    .join(' ')
    .trim()

  return nombre || chat.wa_username || chat.wa_id || 'Sin nombre'
}

/**
 * Los chats de un día con su dato puesto.
 *
 * `date` va en yyyy-mm-dd. La etapa sale del tablero del embudo; lo que el
 * tablero no cubra se busca contacto por contacto, hasta el tope.
 */
export async function listDayChats(date) {
  const embudo = await getFunnel()

  const [dia, tablero, lineas] = await Promise.all([
    listConversations(date),
    getBoardStages(embudo.uuid),
    getLines(),
  ])

  const chats = dia.chats.map((chat) => {
    const telefono = normalizePhone(chat.wa_id)

    return {
      id: String(chat.wa_id ?? chat.contact_id ?? ''),
      contactId: chat.contact_id ?? null,
      contactUuid: chat.contact_uuid ?? null,
      name: nombreDe(chat),
      phone: telefono,
      waId: chat.wa_id ?? null,
      waUsername: chat.wa_username ?? null,
      /** La línea por la que entró: es la campaña, OUT o Recuperaciones */
      lineId: chat.from_id ?? null,
      line: lineas?.get(chat.from_id)?.name ?? null,
      message: chat.message ?? '',
      messageType: chat.message_type ?? null,
      /** `in` es del cliente, `out` es de la operación */
      direction: chat.type ?? null,
      status: chat.conversation_status ?? null,
      agent: chat.agent?.name ?? chat.agent?.first_name ?? null,
      agentId: chat.agent_id ?? null,
      labels: (chat.labels ?? [])
        .map((label) => label.title ?? label.name)
        .filter(Boolean),
      stage:
        (tablero &&
          (tablero.porUuid.get(chat.contact_uuid) ??
            tablero.porTelefono.get(telefono))) ||
        null,
      createdAt: chat.created_at ?? null,
      updatedAt: chat.updated_at ?? null,
    }
  })

  /**
   * Los que quedaron sin etapa pueden ser dos cosas muy distintas: que de
   * verdad no estén en el embudo, o que el tablero no los alcanzara a traer.
   * Se pregunta por ellos uno por uno para no marcar «en blanco» al que sí
   * tiene dato.
   */
  const sinEtapa = chats.filter((chat) => !chat.stage && chat.phone)

  const porBuscar = sinEtapa.slice(0, MAX_BUSQUEDAS)

  const etapas = await runPooled(
    porBuscar,
    (chat) => buscarEtapa(chat.phone),
    MAX_PARALELO,
  )

  porBuscar.forEach((chat, index) => {
    chat.stage = etapas[index] ?? null
  })

  return {
    date,
    /** En qué zona se contó el día, que es la de la operación */
    timezone: TIMEZONE,
    funnel: {
      uuid: embudo.uuid,
      name: embudo.name,
      lineId: embudo.lineId,
      line: lineas?.get(embudo.lineId)?.name ?? null,
    },
    /** Las líneas de la cuenta, para los filtros por campaña */
    lines: lineas ? [...lineas.values()] : [],
    stages: embudo.stages,
    chats,
    /** Cuántos quedaron sin comprobar por el tope: la app lo avisa */
    pending: Math.max(0, sinEtapa.length - porBuscar.length),
    truncated: dia.truncated,
  }
}
