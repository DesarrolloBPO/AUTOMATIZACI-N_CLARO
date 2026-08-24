import { useCallback, useEffect, useMemo, useRef, useState } from 'react'

import type { DriveItem } from '../services/graph'
import type { FolderChannel, FolderGroup } from '../data/sharepointFolders'

/** Qué le pasó al archivo: entró por primera vez o lo volvieron a tocar */
export type NovedadKind = 'nuevo' | 'modificado'

export interface Novedad {
  /**
   * Identifica el cambio, no el archivo: lleva la huella dentro. Así un mismo
   * archivo modificado tres veces deja tres avisos, pero releer la carpeta no
   * duplica ninguno.
   */
  key: string
  itemId: string
  name: string
  webUrl: string
  size?: number
  kind: NovedadKind
  /** Cuándo lo vio la aplicación, que es lo que ordena la lista */
  seenAt: string
  /** Fecha de modificación que reporta SharePoint */
  modifiedAt: string
  /** Quién lo subió, cuando Graph lo dice */
  by: string | null
  folderId: string
  folderName: string
  folderUrl: string
  /** Null en Base Plana, que no es una carpeta de canal */
  channel: FolderChannel | null
  group: FolderGroup | null
  read: boolean
}

/** Una carpeta vigilada, tal como la arma App con lo que ya leyó la API */
export interface WatchedFolder {
  id: string
  name: string
  url: string
  channel: FolderChannel | null
  group: FolderGroup | null
  /** `null` mientras no se haya leído: distinto de una carpeta vacía */
  files: DriveItem[] | null
  error: string | null
}

export interface FolderWatchData {
  /** De lo más reciente a lo más viejo */
  novedades: Novedad[]
  /** Cuántas están sin leer, que es lo que muestra la campana */
  unread: number
  markAllRead: () => void
  clear: () => void
}

const STORAGE_KEY = 'novedades-sharepoint'

/**
 * Cuántos avisos se guardan.
 *
 * Es una bitácora de lo que fue entrando, no un histórico: para eso está la
 * carpeta en SharePoint. Con cien alcanza para varios días de envíos y lo
 * guardado no crece sin control.
 */
const MAX_NOVEDADES = 100

/** Lo que queda guardado entre recargas de la página */
interface Stored {
  /** Huellas por carpeta: { idCarpeta: { idArchivo: huella } } */
  huellas: Record<string, Record<string, string>>
  novedades: Novedad[]
}

function leerGuardado(): Stored {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)

    if (!raw) return { huellas: {}, novedades: [] }

    const data = JSON.parse(raw) as Partial<Stored>

    return {
      huellas: data.huellas ?? {},
      novedades: Array.isArray(data.novedades) ? data.novedades : [],
    }
  } catch {
    // Guardado a medias o de una versión vieja: se arranca de cero, que es
    // solo perder los avisos, no los archivos
    return { huellas: {}, novedades: [] }
  }
}

/**
 * Lo que distingue una versión de un archivo de la siguiente.
 *
 * La fecha de modificación sola no basta: SharePoint la deja igual en algunos
 * reemplazos, y ahí el tamaño sí cambia.
 */
function huellaDe(file: DriveItem) {
  return `${file.lastModifiedDateTime}|${file.size ?? 0}`
}

function mismasHuellas(a: Record<string, string>, b: Record<string, string>) {
  const clavesA = Object.keys(a)

  if (clavesA.length !== Object.keys(b).length) return false

  return clavesA.every((clave) => a[clave] === b[clave])
}

/**
 * Avisa cuando entra o cambia un archivo en las carpetas que ya se leen.
 *
 * No le pega a SharePoint: se cuelga de lo que `useSharePoint` y `useBasePlana`
 * traen en cada sondeo, y compara contra la huella de la vuelta anterior.
 *
 * La huella vive en `localStorage`, así que lo que entre con la aplicación
 * cerrada aparece al volver a abrirla. La primera vez —o cuando aparece una
 * carpeta que no se había leído nunca— solo se guarda la huella, **sin
 * avisar**: si no, el estreno sacaría un aviso por cada base histórica que ya
 * está en la carpeta.
 */
export function useFolderWatch(folders: WatchedFolder[]): FolderWatchData {
  const guardado = useRef<Stored | null>(null)

  guardado.current ??= leerGuardado()

  const [novedades, setNovedades] = useState<Novedad[]>(
    () => (guardado.current as Stored).novedades,
  )

  /** Escribe huellas y avisos de una sola vez: van juntos o no van */
  const persistir = useCallback((lista: Novedad[]) => {
    const estado = guardado.current as Stored

    estado.novedades = lista

    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(estado))
    } catch {
      // Sin espacio o en modo privado: la pantalla sigue andando con lo que
      // tiene en memoria, solo que no sobrevive a recargar
    }
  }, [])

  useEffect(() => {
    // Las que aún no se leen y las que fallaron se dejan como estaban: una
    // lectura fallida llega con la lista vacía y borraría la huella buena
    const usables = folders.filter((folder) => folder.files && !folder.error)

    if (!usables.length) return

    const { huellas } = guardado.current as Stored
    const nuevas: Novedad[] = []
    const seenAt = new Date().toISOString()

    let cambio = false

    for (const folder of usables) {
      const previas = huellas[folder.id]
      const actuales: Record<string, string> = {}

      for (const file of folder.files as DriveItem[]) {
        const huella = huellaDe(file)

        actuales[file.id] = huella

        const anterior = previas?.[file.id]

        if (anterior === huella) continue

        // Sin huella previa de la carpeta no hay con qué comparar: esta
        // lectura queda como el punto de partida
        if (!previas) continue

        nuevas.push({
          key: `${file.id}:${huella}`,
          itemId: file.id,
          name: file.name,
          webUrl: file.webUrl,
          size: file.size,
          kind: anterior ? 'modificado' : 'nuevo',
          seenAt,
          modifiedAt: file.lastModifiedDateTime,
          by: file.lastModifiedBy?.user?.displayName ?? null,
          folderId: folder.id,
          folderName: folder.name,
          folderUrl: folder.url,
          channel: folder.channel,
          group: folder.group,
          read: false,
        })
      }

      if (!previas || !mismasHuellas(previas, actuales)) {
        // Se reemplaza en vez de mezclar: lo que ya no está en la carpeta se va
        // con ella y la huella no crece para siempre
        huellas[folder.id] = actuales
        cambio = true
      }
    }

    if (!cambio) return

    // La lista de referencia es la del ref y no la del estado: así el efecto no
    // tiene que depender de `novedades` —dependencia que lo haría correr en
    // cada aviso— y lo que se guarda es siempre lo último escrito
    const previas = (guardado.current as Stored).novedades

    const vistas = new Set(previas.map((novedad) => novedad.key))
    const frescas = nuevas.filter((novedad) => !vistas.has(novedad.key))

    if (!frescas.length) {
      // Cambió la huella pero no hay nada que contar —archivos borrados, o el
      // estreno de una carpeta—: se guarda igual para no volver a compararlo
      persistir(previas)

      return
    }

    // Dentro de una misma vuelta, primero lo que SharePoint tocó al final
    frescas.sort((a, b) => b.modifiedAt.localeCompare(a.modifiedAt))

    const lista = [...frescas, ...previas].slice(0, MAX_NOVEDADES)

    persistir(lista)
    setNovedades(lista)
  }, [folders, persistir])

  const markAllRead = useCallback(() => {
    const previas = (guardado.current as Stored).novedades

    if (previas.every((novedad) => novedad.read)) return

    const lista = previas.map((novedad) => ({ ...novedad, read: true }))

    persistir(lista)
    setNovedades(lista)
  }, [persistir])

  const clear = useCallback(() => {
    // Las huellas se quedan: borrar la bitácora no puede hacer que las bases
    // que ya están en la carpeta vuelvan a contarse como nuevas
    persistir([])
    setNovedades([])
  }, [persistir])

  const unread = useMemo(
    () => novedades.filter((novedad) => !novedad.read).length,
    [novedades],
  )

  return { novedades, unread, markAllRead, clear }
}
