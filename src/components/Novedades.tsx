import { useMemo, useState } from 'react'

import { groupLabels } from '../data/sharepointFolders'
import type { FolderChannel } from '../data/sharepointFolders'
import type { DriveItem } from '../services/graph'
import { safeFileName, saveBlob, stripExtension } from '../services/download'
import type {
  FolderWatchData,
  Novedad,
  WatchedFolder,
} from '../hooks/useFolderWatch'

interface NovedadesProps {
  darkMode: boolean
  /** Las carpetas vigiladas, con lo que trajo la última lectura */
  folders: WatchedFolder[]
  watch: FolderWatchData
  /** Si hay una relectura a mano en curso */
  refreshing: boolean
  /** Error general de la API, si la lectura entera falló */
  error: string | null
  lastSync: Date | null
  onRefresh: () => void
  /** Baja el contenido de un archivo de SharePoint, por su id */
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>
}

/** Un archivo con la carpeta de la que salió y, si la hay, su novedad */
interface Fila {
  file: DriveItem
  folder: WatchedFolder
  novedad: Novedad | null
}

/** Columnas por las que se puede ordenar el listado */
type SortKey = 'estado' | 'name' | 'channel' | 'group' | 'modified' | 'size'

const columns: { key: SortKey; label: string; align: 'left' | 'right' }[] = [
  { key: 'estado', label: 'Estado', align: 'left' },
  { key: 'name', label: 'Archivo', align: 'left' },
  { key: 'channel', label: 'Canal', align: 'left' },
  { key: 'group', label: 'Grupo', align: 'left' },
  { key: 'modified', label: 'Modificado', align: 'left' },
  { key: 'size', label: 'Tamaño', align: 'right' },
]

/** Color de la etiqueta de cada canal, como en la tabla de envíos */
const channelBadges: Record<FolderChannel, string> = {
  Voice: 'bg-purple-100 text-purple-700',
  SMS: 'bg-blue-100 text-blue-700',
  Blaster: 'bg-orange-100 text-orange-700',
  WhatsApp: 'bg-green-100 text-green-700',
}

/** Cuadrito de color de cada canal, igual al de las carpetas en SharePoint */
const channelColors: Record<FolderChannel, string> = {
  Voice: 'bg-purple-500',
  SMS: 'bg-blue-500',
  Blaster: 'bg-orange-500',
  WhatsApp: 'bg-green-500',
}

/**
 * Cuántas filas se pintan de una.
 *
 * Las carpetas guardan las bases de meses, así que la lista puede ser de miles
 * de archivos y pintarlas todas trabaría la pantalla. Lo importante está
 * arriba —se ordena de lo más reciente a lo más viejo— y el resto se pide con
 * el botón de abajo.
 */
const PAGINA = 100

function formatSize(bytes?: number) {
  if (!bytes) return ''

  const units = ['B', 'KB', 'MB', 'GB']
  let size = bytes
  let unit = 0

  while (size >= 1024 && unit < units.length - 1) {
    size /= 1024
    unit += 1
  }

  return `${size.toFixed(size < 10 && unit > 0 ? 1 : 0)} ${units[unit]}`
}

function fechaCompleta(iso: string) {
  return new Date(iso).toLocaleString('es-CO', {
    dateStyle: 'short',
    timeStyle: 'short',
  })
}

/**
 * El día de una fecha en formato yyyy-mm-dd, **en hora local**.
 *
 * Graph devuelve las fechas en UTC, y cortar por ahí correría el día: una base
 * que entró a las 7 de la noche en Colombia es del día siguiente en UTC y no
 * saldría al filtrar por hoy. Se arma con getFullYear/getMonth/getDate, que ya
 * responden en la hora del equipo.
 */
function diaLocal(iso: string) {
  const date = new Date(iso)
  const pad = (value: number) => String(value).padStart(2, '0')

  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
}

/** El día de hoy, y el de hace N días, como los espera un input de fecha */
function hace(dias: number) {
  const date = new Date()

  date.setDate(date.getDate() - dias)

  return diaLocal(date.toISOString())
}

/** La carpeta escrita como se lee: «Recuperaciones · SMS» */
function nombreDeCarpeta(folder: {
  name: string
  group: WatchedFolder['group']
  channel: WatchedFolder['channel']
}) {
  if (!folder.group || !folder.channel) return folder.name

  return `${groupLabels[folder.group]} · ${folder.channel}`
}

/** La última entrada de una carpeta, para el resumen de abajo */
function ultimaDe(files: DriveItem[] | null) {
  if (!files?.length) return null

  return files.reduce((ultima, file) =>
    file.lastModifiedDateTime > ultima.lastModifiedDateTime ? file : ultima,
  )
}

/**
 * Compara dos filas por la columna elegida, siempre de menor a mayor: la
 * dirección la aplica quien llama.
 */
function compare(a: Fila, b: Fila, key: SortKey) {
  if (key === 'size') return (a.file.size ?? -1) - (b.file.size ?? -1)

  if (key === 'modified') {
    return a.file.lastModifiedDateTime.localeCompare(
      b.file.lastModifiedDateTime,
    )
  }

  // Lo nuevo primero al ordenar descendente, que es como se quiere mirar
  if (key === 'estado') {
    const peso = (fila: Fila) =>
      !fila.novedad ? 0 : fila.novedad.read ? 1 : 2

    return peso(a) - peso(b)
  }

  if (key === 'name') {
    return a.file.name.localeCompare(b.file.name, 'es', { numeric: true })
  }

  return String(a.folder[key] ?? '').localeCompare(
    String(b.folder[key] ?? ''),
    'es',
  )
}

/**
 * Todo lo que hay en las carpetas de SharePoint, con lo nuevo resaltado.
 *
 * No lee nada por su cuenta: pinta lo que `useSharePoint` y `useBasePlana` ya
 * traen en cada sondeo, y `useFolderWatch` le dice cuáles archivos entraron o
 * cambiaron desde la última vez. Arranca por fecha, de lo más reciente a lo
 * más viejo, así que lo que acaba de entrar queda arriba y además marcado.
 */
function Novedades({
  darkMode,
  folders,
  watch,
  refreshing,
  error,
  lastSync,
  onRefresh,
  fetchFileBuffer,
}: NovedadesProps) {
  /** Carpeta desplegada en el resumen de abajo */
  const [openFolder, setOpenFolder] = useState<string | null>(null)

  /**
   * Campaña y canal, cada uno por su lado. Vacío = todas / todos.
   *
   * Antes iban juntos en un solo desplegable de carpetas —«Recuperaciones ·
   * SMS»— y eso obligaba a elegir la pareja completa: no había forma de pedir
   * todos los SMS, ni una campaña entera.
   *
   * La campaña guarda el grupo (`RECUPERACIONES`, `OUT`) salvo en las carpetas
   * que no tienen grupo, como Base Plana, donde guarda el id: así esa se sigue
   * pudiendo mirar sola, como antes.
   */
  const [campanaFilter, setCampanaFilter] = useState<string>('')
  const [canalFilter, setCanalFilter] = useState<string>('')

  /** Si se esconde todo lo que no sea novedad */
  const [soloNuevos, setSoloNuevos] = useState(false)

  const [busqueda, setBusqueda] = useState('')

  /** Rango de días, en yyyy-mm-dd; vacío es sin límite, como en el panel */
  const [desde, setDesde] = useState('')
  const [hasta, setHasta] = useState('')

  /** Cuántas filas se están mostrando; sube con «Ver más» */
  const [limite, setLimite] = useState(PAGINA)

  /**
   * Pone el rango de un atajo; si ya está puesto, lo quita. Volver a tocar el
   * atajo marcado es la forma de salir de él sin ir a los campos de fecha.
   */
  const verRango = (rango: { desde: string; hasta: string }) => {
    const activo = desde === rango.desde && hasta === rango.hasta

    setDesde(activo ? '' : rango.desde)
    setHasta(activo ? '' : rango.hasta)
    setLimite(PAGINA)
  }

  const limpiarFiltros = () => {
    setBusqueda('')
    setCampanaFilter('')
    setCanalFilter('')
    setSoloNuevos(false)
    setDesde('')
    setHasta('')
    setLimite(PAGINA)
  }

  const hayFiltros =
    Boolean(busqueda || campanaFilter || canalFilter || desde || hasta) ||
    soloNuevos

  const [sort, setSort] = useState<{ key: SortKey; asc: boolean }>({
    key: 'modified',
    asc: false,
  })

  /** Clic en una columna: cambia el sentido si ya era esa, si no la estrena */
  const toggleSort = (key: SortKey) => {
    setSort((actual) =>
      actual.key === key
        ? { key, asc: !actual.asc }
        : // Fecha, tamaño y estado se miran de mayor a menor; los textos, al revés
          { key, asc: key === 'name' || key === 'channel' || key === 'group' },
    )
  }

  /**
   * La novedad de cada archivo, por id.
   *
   * La lista viene de lo más reciente a lo más viejo, así que la primera que
   * aparece es la última vez que ese archivo se movió: si lo reemplazaron tres
   * veces, manda «modificado» y no el «nuevo» del principio.
   */
  const novedadPorId = useMemo(() => {
    const mapa = new Map<string, Novedad>()

    for (const novedad of watch.novedades) {
      if (!mapa.has(novedad.itemId)) mapa.set(novedad.itemId, novedad)
    }

    return mapa
  }, [watch.novedades])

  /** Todos los archivos de todas las carpetas */
  const filas = useMemo(() => {
    const lista: Fila[] = []

    for (const folder of folders) {
      if (!folder.files) continue

      for (const file of folder.files) {
        lista.push({
          file,
          folder,
          novedad: novedadPorId.get(file.id) ?? null,
        })
      }
    }

    return lista
  }, [folders, novedadPorId])

  /**
   * Las campañas y los canales que hay, sacados de las carpetas vigiladas.
   *
   * Se derivan en vez de escribirse a mano para que una carpeta nueva salga
   * sola en los dos desplegables.
   */
  const campanas = useMemo(() => {
    const vistas = new Map<string, string>()

    for (const folder of folders) {
      if (folder.group) vistas.set(folder.group, groupLabels[folder.group])
      else vistas.set(folder.id, folder.name)
    }

    return [...vistas].map(([value, label]) => ({ value, label }))
  }, [folders])

  const canales = useMemo(() => {
    const vistos = new Set<string>()

    for (const folder of folders) {
      if (folder.channel) vistos.add(folder.channel)
    }

    return [...vistos]
  }, [folders])

  const filtradas = useMemo(() => {
    const texto = busqueda.trim().toLowerCase()

    const resultado = filas.filter((fila) => {
      if (campanaFilter) {
        // Las carpetas sin grupo se filtran por id: no hay campaña que mirar
        const suya = fila.folder.group ?? fila.folder.id

        if (suya !== campanaFilter) return false
      }

      if (canalFilter && fila.folder.channel !== canalFilter) return false

      if (soloNuevos && !fila.novedad) return false

      if (texto && !fila.file.name.toLowerCase().includes(texto)) return false

      if (desde || hasta) {
        // Se corta por el día del archivo, no por el día en que se vio: lo que
        // se busca es «qué se subió el martes», y eso lo dice la modificación
        const dia = diaLocal(fila.file.lastModifiedDateTime)

        if (desde && dia < desde) return false
        if (hasta && dia > hasta) return false
      }

      return true
    })

    return resultado.sort((a, b) =>
      sort.asc ? compare(a, b, sort.key) : compare(b, a, sort.key),
    )
  }, [
    filas,
    campanaFilter,
    canalFilter,
    soloNuevos,
    busqueda,
    desde,
    hasta,
    sort,
  ])

  /** Cuántos de los filtrados están marcados como novedad */
  const nuevos = useMemo(
    () => filtradas.filter((fila) => fila.novedad).length,
    [filtradas],
  )

  /** Novedades por carpeta, para el contador del resumen de abajo */
  const nuevosPorCarpeta = useMemo(() => {
    const cuenta = new Map<string, number>()

    for (const fila of filas) {
      if (!fila.novedad) continue

      cuenta.set(fila.folder.id, (cuenta.get(fila.folder.id) ?? 0) + 1)
    }

    return cuenta
  }, [filas])

  const leyendo = folders.some((folder) => !folder.files && !folder.error)

  /** Las filas que se están pintando ahora mismo */
  const visibles = useMemo(
    () => filtradas.slice(0, limite),
    [filtradas, limite],
  )

  /**
   * Los archivos marcados para bajar juntos, por id.
   *
   * Se guarda el archivo entero y no solo el id porque la marca sobrevive a
   * los filtros: se puede marcar algo en SMS, cambiar a Voice y seguir
   * marcando. Cuando se arma el zip esas filas ya no están a la vista, pero el
   * nombre de cada archivo sí hace falta.
   */
  const [seleccion, setSeleccion] = useState<Map<string, DriveItem>>(new Map())

  /** El archivo que se está bajando de a uno, para desactivar su botón */
  const [bajando, setBajando] = useState<string | null>(null)

  /** Cuántos van de la descarga en grupo; null cuando no hay ninguna */
  const [progreso, setProgreso] = useState<{
    hechos: number
    total: number
  } | null>(null)

  const [descargaError, setDescargaError] = useState<string | null>(null)

  const marcados = [...seleccion.values()]

  /** Si todo lo que se está viendo ya está marcado */
  const todosVisibles =
    visibles.length > 0 && visibles.every(({ file }) => seleccion.has(file.id))

  const toggleMarca = (file: DriveItem) => {
    setSeleccion((actual) => {
      const copia = new Map(actual)

      if (copia.has(file.id)) copia.delete(file.id)
      else copia.set(file.id, file)

      return copia
    })
  }

  /** La casilla del encabezado: marca o desmarca lo que está a la vista */
  const toggleVisibles = () => {
    setSeleccion((actual) => {
      const copia = new Map(actual)

      if (todosVisibles) {
        for (const { file } of visibles) copia.delete(file.id)
      } else {
        for (const { file } of visibles) copia.set(file.id, file)
      }

      return copia
    })
  }

  /** Baja un archivo tal como está en SharePoint */
  const descargarUno = async (file: DriveItem) => {
    setBajando(file.id)
    setDescargaError(null)

    try {
      const buffer = await fetchFileBuffer(file.id)

      saveBlob(new Blob([buffer]), safeFileName(file.name))
    } catch (cause) {
      setDescargaError(
        `${file.name}: ${
          cause instanceof Error ? cause.message : 'no se pudo descargar.'
        }`,
      )
    } finally {
      setBajando(null)
    }
  }

  /**
   * Baja los marcados en un solo zip.
   *
   * Se piden uno por uno y no todos a la vez: Graph rechaza las peticiones
   * seguidas. Si alguno falla, los demás siguen y al final se dice cuáles
   * quedaron por fuera, en vez de perder la descarga entera por uno.
   *
   * Van en zip y no sueltos porque el navegador pide permiso cuando una misma
   * página dispara varias descargas seguidas. Si es uno solo no hay zip que
   * valga: se baja el archivo tal cual.
   */
  const descargarMarcados = async () => {
    if (marcados.length === 0) return
    if (marcados.length === 1) return descargarUno(marcados[0])

    setProgreso({ hechos: 0, total: marcados.length })
    setDescargaError(null)

    // JSZip solo hace falta aquí, así que se carga en este momento
    const { default: JSZip } = await import('jszip')
    const zip = new JSZip()

    const fallaron: string[] = []

    /** Nombres ya usados: dos carpetas pueden traer el mismo archivo */
    const usados = new Set<string>()

    for (const [indice, file] of marcados.entries()) {
      try {
        const buffer = await fetchFileBuffer(file.id)

        const sinExtension = stripExtension(file.name)
        const base = safeFileName(sinExtension)
        const extension = file.name.slice(sinExtension.length)

        let nombre = `${base}${extension}`
        let copia = 2

        while (usados.has(nombre)) {
          nombre = `${base} (${copia})${extension}`
          copia += 1
        }

        usados.add(nombre)
        zip.file(nombre, buffer)
      } catch {
        fallaron.push(file.name)
      }

      setProgreso({ hechos: indice + 1, total: marcados.length })
    }

    if (usados.size > 0) {
      saveBlob(
        await zip.generateAsync({ type: 'blob' }),
        `Novedades ${hace(0)}.zip`,
      )
    }

    setProgreso(null)

    if (fallaron.length > 0) {
      setDescargaError(
        `No se pudieron bajar ${fallaron.length} de ${marcados.length}: ` +
          `${fallaron.join(', ')}.`,
      )
    }
  }

  const card = darkMode
    ? 'bg-[#111827] border-slate-700'
    : 'bg-white border-slate-200'

  const titulo = darkMode ? 'text-white' : 'text-slate-900'
  const suave = darkMode ? 'text-slate-400' : 'text-slate-500'
  const texto = darkMode ? 'text-slate-200' : 'text-slate-700'
  const linea = darkMode ? 'border-slate-700' : 'border-slate-200'
  const hover = darkMode ? 'hover:bg-slate-800/60' : 'hover:bg-slate-50'

  /**
   * El fondo va en cada th y no en el thead: si no, las filas se ven por
   * debajo del encabezado al hacer scroll.
   */
  const thClass = `sticky top-0 z-10 px-5 py-3 text-xs font-semibold uppercase tracking-wide ${
    darkMode ? 'bg-slate-800 text-slate-400' : 'bg-slate-50 text-slate-500'
  }`

  const campo = `px-3 py-1.5 text-sm rounded-lg border outline-none focus:ring-2 focus:ring-blue-500 ${
    darkMode
      ? 'bg-slate-800 border-slate-700 text-slate-200'
      : 'bg-white border-slate-300 text-slate-700'
  }`

  const boton = `px-4 py-2 text-sm font-medium rounded-lg border transition-colors disabled:opacity-50 disabled:cursor-not-allowed ${
    darkMode
      ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
      : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
  }`

  return (
    <div className="space-y-6">

      {/* Título */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <div className="flex flex-wrap items-center gap-3">
            <h1 className={`text-2xl font-bold transition-colors ${titulo}`}>
              Novedades
            </h1>

            {watch.unread > 0 && (
              <span className="px-2.5 py-1 text-sm font-semibold rounded-lg bg-blue-600 text-white">
                {watch.unread} sin ver
              </span>
            )}
          </div>

          <p className={`mt-1 transition-colors ${suave}`}>
            Todo lo que hay en las {folders.length} carpetas vigiladas de
            SharePoint, de lo más reciente a lo más viejo. Lo que entra queda
            resaltado.

            {lastSync && ` Leído ${lastSync.toLocaleTimeString('es-CO')}.`}
          </p>
        </div>

        <div className="shrink-0 flex items-center gap-3">
          {watch.unread > 0 && (
            <button onClick={watch.markAllRead} className={boton}>
              Marcar como visto
            </button>
          )}

          <button onClick={onRefresh} disabled={refreshing} className={boton}>
            {refreshing ? 'Leyendo carpetas…' : 'Actualizar'}
          </button>
        </div>
      </div>

      {/* Error general: la API caída o mal configurada */}
      {error && (
        <div className="rounded-xl border border-red-200 bg-red-50 px-5 py-4">
          <p className="text-sm text-red-700">{error}</p>
        </div>
      )}

      {/* Un archivo que no se dejó bajar. Va aparte del error de arriba: ese
          es de la lectura entera y este de una descarga suelta */}
      {descargaError && (
        <div className="rounded-xl border border-red-200 bg-red-50 px-5 py-4 flex items-start justify-between gap-4">
          <p className="text-sm text-red-700">{descargaError}</p>

          <button
            onClick={() => setDescargaError(null)}
            className="shrink-0 text-xs font-medium text-red-600 hover:underline"
          >
            Cerrar
          </button>
        </div>
      )}

      {/* Listado */}
      <div className={`border rounded-xl ${card}`}>
        <div className={`px-5 py-4 border-b ${linea}`}>
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className={`font-semibold ${titulo}`}>
              Archivos

              <span className={`ml-2 font-normal text-sm ${suave}`}>
                {filtradas.length}
                {nuevos > 0 && ` · ${nuevos} con novedad`}
              </span>
            </h2>

            <div className="flex flex-wrap items-center gap-3">
              <input
                type="search"
                value={busqueda}
                onChange={(event) => setBusqueda(event.target.value)}
                placeholder="Buscar por nombre…"
                className={`${campo} w-52`}
              />

              {/* Campaña y canal, cada uno por su lado */}
              <select
                value={campanaFilter}
                onChange={(event) => setCampanaFilter(event.target.value)}
                className={campo}
              >
                <option value="">Todas las campañas</option>

                {campanas.map((campana) => (
                  <option key={campana.value} value={campana.value}>
                    {campana.label}
                  </option>
                ))}
              </select>

              <select
                value={canalFilter}
                onChange={(event) => setCanalFilter(event.target.value)}
                className={campo}
              >
                <option value="">Todos los canales</option>

                {canales.map((canal) => (
                  <option key={canal} value={canal}>
                    {canal}
                  </option>
                ))}
              </select>

              <label
                className={`flex items-center gap-2 text-sm cursor-pointer ${texto}`}
              >
                <input
                  type="checkbox"
                  checked={soloNuevos}
                  onChange={(event) => setSoloNuevos(event.target.checked)}
                  className="w-4 h-4 accent-blue-600"
                />
                Solo lo nuevo
              </label>
            </div>
          </div>

          {/* Filtro por día. Va aparte porque es de otra naturaleza: los de
              arriba dicen «cuál archivo» y este dice «de cuándo» */}
          <div className={`mt-3 pt-3 border-t flex flex-wrap items-end gap-3 ${linea}`}>

            <div>
              <label className={`block text-[11px] mb-1 ${suave}`}>Desde</label>

              <input
                type="date"
                value={desde}
                max={hasta || undefined}
                onChange={(event) => {
                  setDesde(event.target.value)
                  setLimite(PAGINA)
                }}
                className={campo}
              />
            </div>

            <div>
              <label className={`block text-[11px] mb-1 ${suave}`}>Hasta</label>

              <input
                type="date"
                value={hasta}
                min={desde || undefined}
                onChange={(event) => {
                  setHasta(event.target.value)
                  setLimite(PAGINA)
                }}
                className={campo}
              />
            </div>

            {/* Atajos: un día suelto es lo que se mira casi siempre */}
            <div className="flex items-center gap-2">
              {[
                { label: 'Hoy', desde: hace(0), hasta: hace(0) },
                { label: 'Ayer', desde: hace(1), hasta: hace(1) },
                { label: 'Últimos 7 días', desde: hace(6), hasta: hace(0) },
                { label: 'Últimos 30 días', desde: hace(29), hasta: hace(0) },
              ].map((atajo) => {
                // El que está puesto se marca en azul: si no, no hay forma de
                // saber por cuál rango se está mirando
                const activo =
                  desde === atajo.desde && hasta === atajo.hasta

                return (
                  <button
                    key={atajo.label}
                    onClick={() => verRango(atajo)}
                    className={`px-2.5 py-1.5 text-xs font-medium rounded-lg border transition-colors ${
                      activo
                        ? 'bg-blue-600 border-blue-600 text-white hover:bg-blue-700'
                        : darkMode
                          ? 'border-slate-700 text-slate-300 hover:bg-slate-800'
                          : 'border-slate-300 text-slate-600 hover:bg-slate-50'
                    }`}
                  >
                    {atajo.label}
                  </button>
                )
              })}
            </div>

            <div className="ml-auto flex items-center gap-4">
              {hayFiltros && (
                <button
                  onClick={limpiarFiltros}
                  className="text-xs font-medium text-blue-500 hover:underline"
                >
                  Limpiar filtros
                </button>
              )}

              {watch.novedades.length > 0 && (
                <button
                  onClick={watch.clear}
                  className={`text-xs hover:underline ${suave}`}
                >
                  Quitar las marcas de novedad
                </button>
              )}
            </div>

          </div>
        </div>

        {/* Lo marcado, con el botón para bajarlo todo junto */}
        {seleccion.size > 0 && (
          <div
            className={`px-5 py-3 border-b flex flex-wrap items-center gap-3 ${linea} ${
              darkMode ? 'bg-slate-800/50' : 'bg-slate-50'
            }`}
          >
            <span className={`text-sm font-medium ${texto}`}>
              {seleccion.size}
              {seleccion.size === 1
                ? ' archivo marcado'
                : ' archivos marcados'}
            </span>

            <button
              onClick={() => void descargarMarcados()}
              disabled={progreso !== null || bajando !== null}
              className={boton}
            >
              {progreso
                ? `Bajando ${progreso.hechos} de ${progreso.total}…`
                : seleccion.size === 1
                  ? 'Descargar'
                  : 'Descargar en un zip'}
            </button>

            <button
              onClick={() => setSeleccion(new Map())}
              className={`text-xs hover:underline ${suave}`}
            >
              Quitar las marcas
            </button>
          </div>
        )}

        {filtradas.length === 0 ? (
          <div className="px-5 py-12 text-center">
            <p className={`text-sm ${suave}`}>
              {leyendo
                ? 'Leyendo las carpetas…'
                : hayFiltros
                  ? soloNuevos
                    ? 'No entró nada nuevo con esos filtros.'
                    : 'Nada que coincida con los filtros.'
                  : 'Las carpetas están vacías.'}
            </p>

            {hayFiltros && !leyendo && (
              <button
                onClick={limpiarFiltros}
                className="mt-2 text-sm font-medium text-blue-500 hover:underline"
              >
                Limpiar filtros
              </button>
            )}

            {soloNuevos && !leyendo && (
              <p className={`mt-1 text-xs ${suave}`}>
                Lo que ya estaba cuando se abrió la aplicación por primera vez
                no cuenta como novedad: solo se marca lo que entre desde
                entonces.
              </p>
            )}
          </div>
        ) : (
          <>
            {/* El scroll vive aquí dentro, no en la página */}
            <div className="overflow-auto max-h-[65vh]">
              <table className="w-full">
                <thead>
                  <tr>
                    {/* Marcar para bajar varios de una */}
                    <th className={`${thClass} w-10 text-left`}>
                      <input
                        type="checkbox"
                        checked={todosVisibles}
                        onChange={toggleVisibles}
                        title="Marcar todo lo que se está viendo"
                        className="w-4 h-4 align-middle accent-blue-600 cursor-pointer"
                      />
                    </th>

                    {columns.map(({ key, label, align }) => {
                      const activa = sort.key === key

                      return (
                        <th
                          key={key}
                          className={`${
                            align === 'right' ? 'text-right' : 'text-left'
                          } ${thClass}`}
                        >
                          <button
                            onClick={() => toggleSort(key)}
                            title={`Ordenar por ${label.toLowerCase()}`}
                            className={`inline-flex items-center gap-1 ${
                              activa
                                ? darkMode
                                  ? 'text-slate-200'
                                  : 'text-slate-800'
                                : ''
                            }`}
                          >
                            {label}

                            <span className="text-xs opacity-60">
                              {activa ? (sort.asc ? '▲' : '▼') : '⇅'}
                            </span>
                          </button>
                        </th>
                      )
                    })}

                    <th className={`${thClass} text-right`}>Descargar</th>
                  </tr>
                </thead>

                <tbody>
                  {visibles.map(({ file, folder, novedad }) => {
                    // Lo nuevo se marca por tres lados a la vez —barra, fondo
                    // y etiqueta— para que salte sin tener que leer
                    const resaltado = novedad
                      ? novedad.read
                        ? darkMode
                          ? 'border-l-4 border-l-blue-800'
                          : 'border-l-4 border-l-blue-200'
                        : darkMode
                          ? 'border-l-4 border-l-blue-500 bg-blue-950/30'
                          : 'border-l-4 border-l-blue-500 bg-blue-50/70'
                      : 'border-l-4 border-l-transparent'

                    return (
                      <tr
                        key={`${folder.id}:${file.id}`}
                        className={`border-t ${linea} ${hover} ${resaltado}`}
                      >
                        {/* Marca */}
                        <td className="px-5 py-3">
                          <input
                            type="checkbox"
                            checked={seleccion.has(file.id)}
                            onChange={() => toggleMarca(file)}
                            title={`Marcar ${file.name}`}
                            className="w-4 h-4 align-middle accent-blue-600 cursor-pointer"
                          />
                        </td>

                        {/* Estado */}
                        <td className="px-5 py-3 whitespace-nowrap">
                          {novedad ? (
                            <span
                              className={`px-2 py-0.5 text-[10px] font-semibold uppercase rounded ${
                                novedad.kind === 'nuevo'
                                  ? 'bg-green-100 text-green-800'
                                  : 'bg-amber-100 text-amber-800'
                              }`}
                            >
                              {novedad.kind}
                            </span>
                          ) : (
                            <span className={`text-xs ${suave}`}>—</span>
                          )}
                        </td>

                        {/* Archivo */}
                        <td className="px-5 py-3 max-w-md">
                          <a
                            href={file.webUrl}
                            target="_blank"
                            rel="noreferrer"
                            title={file.name}
                            className={`block text-sm truncate hover:underline ${
                              novedad && !novedad.read
                                ? `font-semibold ${darkMode ? 'text-white' : 'text-slate-900'}`
                                : `font-medium ${texto}`
                            }`}
                          >
                            {file.name}
                          </a>

                          {file.lastModifiedBy?.user?.displayName && (
                            <span className={`block text-xs truncate ${suave}`}>
                              {file.lastModifiedBy.user.displayName}
                            </span>
                          )}
                        </td>

                        {/* Canal */}
                        <td className="px-5 py-3 whitespace-nowrap">
                          {folder.channel ? (
                            <span
                              className={`px-2 py-0.5 text-xs font-medium rounded ${channelBadges[folder.channel]}`}
                            >
                              {folder.channel}
                            </span>
                          ) : (
                            <span className={`text-xs ${suave}`}>—</span>
                          )}
                        </td>

                        {/* Grupo */}
                        <td
                          className={`px-5 py-3 text-sm whitespace-nowrap ${texto}`}
                        >
                          {folder.group ? (
                            groupLabels[folder.group]
                          ) : (
                            <a
                              href={folder.url}
                              target="_blank"
                              rel="noreferrer"
                              className="hover:underline"
                            >
                              {folder.name}
                            </a>
                          )}
                        </td>

                        {/* Modificado */}
                        <td
                          className={`px-5 py-3 text-sm whitespace-nowrap tabular-nums ${texto}`}
                        >
                          {fechaCompleta(file.lastModifiedDateTime)}
                        </td>

                        {/* Tamaño */}
                        <td
                          className={`px-5 py-3 text-sm text-right whitespace-nowrap tabular-nums ${suave}`}
                        >
                          {formatSize(file.size) || '—'}
                        </td>

                        {/* Descargar */}
                        <td className="px-5 py-3 text-right whitespace-nowrap">
                          <button
                            onClick={() => void descargarUno(file)}
                            disabled={bajando !== null || progreso !== null}
                            title={`Descargar ${file.name}`}
                            className={`px-2.5 py-1 text-xs font-medium rounded-lg border transition-colors disabled:opacity-50 disabled:cursor-not-allowed ${
                              darkMode
                                ? 'border-slate-700 text-slate-300 hover:bg-slate-800'
                                : 'border-slate-300 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            {bajando === file.id ? 'Bajando…' : 'Descargar'}
                          </button>
                        </td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>

            {/* El resto de la lista, que no se pinta de una para no trabar */}
            {filtradas.length > limite && (
              <div className={`px-5 py-4 border-t text-center ${linea}`}>
                <button
                  onClick={() => setLimite((actual) => actual + PAGINA)}
                  className={boton}
                >
                  Ver más
                </button>

                <p className={`mt-2 text-xs ${suave}`}>
                  Mostrando {limite} de {filtradas.length}.
                </p>
              </div>
              
            )}
            
          </>
        )}
      </div>

      {/* Carpetas vigiladas */}
      <div className={`border rounded-xl overflow-hidden ${card}`}>
        <div className={`px-5 py-4 border-b ${linea}`}>
          <h2 className={`font-semibold ${titulo}`}>Carpetas vigiladas</h2>

          <p className={`text-sm mt-1 ${suave}`}>
            Las bases enviadas a operación, por grupo y canal, más la carpeta
            de bases planas. Toca una para filtrar la lista de arriba.
          </p>
        </div>

        <ul
          className={`divide-y ${
            darkMode ? 'divide-slate-800' : 'divide-slate-100'
          }`}
        >
          {folders.map((folder) => {
            const isOpen = openFolder === folder.id
            const ultima = ultimaDe(folder.files)
            const conNovedad = nuevosPorCarpeta.get(folder.id) ?? 0

            return (
              <li key={folder.id}>
                <div className={`px-5 py-3 flex items-center gap-3 ${hover}`}>
                  <span
                    className={`w-2.5 h-2.5 rounded-sm shrink-0 ${
                      folder.channel
                        ? channelColors[folder.channel]
                        : 'bg-slate-400'
                    }`}
                  />

                  <button
                    onClick={() => {
                      // El clic en la carpeta pone sus dos filtros a la vez,
                      // que es lo que antes hacía el filtro por carpeta
                      setCampanaFilter(folder.group ?? folder.id)
                      setCanalFilter(folder.channel ?? '')
                      setLimite(PAGINA)
                    }}
                    title={folder.name}
                    className="min-w-0 flex-1 text-left"
                  >
                    <span
                      className={`flex items-center gap-2 text-sm font-medium ${texto}`}
                    >
                      {nombreDeCarpeta(folder)}

                      {conNovedad > 0 && (
                        <span className="px-1.5 py-0.5 text-[10px] font-semibold rounded-full bg-blue-600 text-white">
                          {conNovedad}
                        </span>
                      )}
                    </span>

                    <span className={`block text-xs truncate ${suave}`}>
                      {folder.error
                        ? folder.error
                        : ultima
                          ? `Último: ${ultima.name} · ${fechaCompleta(ultima.lastModifiedDateTime)}`
                          : folder.files
                            ? 'La carpeta está vacía.'
                            : 'Leyendo…'}
                    </span>
                  </button>

                  {folder.error ? (
                    <span className="shrink-0 text-xs text-red-500">error</span>
                  ) : folder.files ? (
                    <div className="shrink-0 flex items-center gap-3">
                      <span className={`text-xs tabular-nums ${suave}`}>
                        {folder.files.length}
                      </span>

                      <a
                        href={folder.url}
                        target="_blank"
                        rel="noreferrer"
                        className="text-xs font-medium text-blue-500 hover:underline"
                      >
                        Abrir
                      </a>

                      <button
                        onClick={() => setOpenFolder(isOpen ? null : folder.id)}
                        className={`text-xs ${suave} hover:underline`}
                      >
                        {isOpen ? 'Ocultar' : 'Ver'}
                      </button>
                    </div>
                  ) : null}
                </div>

                {/* Los últimos archivos de la carpeta */}
                {isOpen && folder.files && (
                  <ul className={`px-5 pb-3 ml-6 border-l space-y-1 ${linea}`}>
                    {folder.files.slice(0, 25).map((file) => (
                      <li key={file.id}>
                        <a
                          href={file.webUrl}
                          target="_blank"
                          rel="noreferrer"
                          className={`block px-2 py-1 rounded ${hover}`}
                        >
                          <span className={`block text-xs truncate ${texto}`}>
                            {file.name}
                          </span>

                          <span className={`block text-[11px] ${suave}`}>
                            {fechaCompleta(file.lastModifiedDateTime)}
                            {file.size ? ` · ${formatSize(file.size)}` : ''}
                          </span>
                        </a>
                      </li>
                    ))}

                    {folder.files.length === 0 && (
                      <li className={`px-2 py-1 text-xs ${suave}`}>
                        La carpeta está vacía.
                      </li>
                    )}

                    {folder.files.length > 25 && (
                      <li className={`px-2 py-1 text-[11px] ${suave}`}>
                        Mostrando 25 de {folder.files.length}. Abre la carpeta
                        en SharePoint para ver el resto.
                      </li>
                    )}
                  </ul>
                )}
              </li>
            )
          })}
        </ul>
      </div>

    </div>
  )
}

export default Novedades
