import { useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'

import {
  BASE_FOLDER_URL,
  folderGroups,
  getFoldersByGroup,
  groupFolderUrls,
  groupLabels,
} from '../data/sharepointFolders'
import type { FolderChannel } from '../data/sharepointFolders'

/** Cuadrito de color de cada canal, igual al del resto de la aplicación */
const channelColors: Record<FolderChannel, string> = {
  Voice: 'bg-purple-500',
  SMS: 'bg-blue-500',
  Blaster: 'bg-orange-500',
  WhatsApp: 'bg-green-500',
}

interface FolderMenuProps {
  darkMode: boolean
  /**
   * La carpeta de bases planas.
   *
   * Va aparte porque no cuelga del árbol de campañas y su ruta se arma en otro
   * lado; si no llega, sencillamente no sale en el menú.
   */
  basePlanaUrl?: string | null
  /** El consolidado de «Activos OT», que va aparte por lo mismo */
  activosOtUrl?: string | null
}

/**
 * Botón para abrir una carpeta de SharePoint sin salir a buscarla.
 *
 * Todas las rutas ya están escritas en `data/sharepointFolders`, que es lo
 * mismo que usa la tabla de envíos: si una carpeta cambia de nombre allá, este
 * menú cambia solo.
 */
function FolderMenu({ darkMode, basePlanaUrl, activosOtUrl }: FolderMenuProps) {
  const [open, setOpen] = useState(false)

  const caja = useRef<HTMLDivElement>(null)

  /** El menú se cierra al tocar por fuera o con Escape, como se espera */
  useEffect(() => {
    if (!open) return

    const alTocar = (event: MouseEvent) => {
      if (!caja.current?.contains(event.target as Node)) setOpen(false)
    }

    const alTeclear = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false)
    }

    document.addEventListener('mousedown', alTocar)
    document.addEventListener('keydown', alTeclear)

    return () => {
      document.removeEventListener('mousedown', alTocar)
      document.removeEventListener('keydown', alTeclear)
    }
  }, [open])

  const linea = darkMode ? 'border-slate-700' : 'border-slate-200'
  const suave = darkMode ? 'text-slate-500' : 'text-slate-400'

  const item = `flex items-center gap-2 px-4 py-2 text-sm transition-colors ${
    darkMode
      ? 'text-slate-200 hover:bg-slate-800'
      : 'text-slate-700 hover:bg-slate-50'
  }`

  /** Cada opción abre la carpeta en otra pestaña y cierra el menú */
  const opcion = (href: string, contenido: ReactNode, key: string) => (
    <a
      key={key}
      href={href}
      target="_blank"
      rel="noreferrer"
      onClick={() => setOpen(false)}
      className={item}
    >
      {contenido}
    </a>
  )

  return (
    <div ref={caja} className="relative">
      <button
        onClick={() => setOpen((actual) => !actual)}
        aria-expanded={open}
        aria-haspopup="menu"
        className={`px-4 py-2 text-sm font-medium rounded-lg border transition-colors inline-flex items-center gap-2 ${
          darkMode
            ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
            : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
        }`}
      >
        Abrir en SharePoint

        <span className={`text-[10px] ${suave}`}>{open ? '▲' : '▼'}</span>
      </button>

      {open && (
        <div
          role="menu"
          className={`absolute right-0 z-30 mt-2 w-64 overflow-hidden rounded-xl border shadow-lg ${
            darkMode
              ? 'bg-[#111827] border-slate-700'
              : 'bg-white border-slate-200'
          }`}
        >
          {/* La raíz y la base plana, que no cuelgan de ninguna campaña */}
          {opcion(BASE_FOLDER_URL, 'Base Enviada a Operación', 'raiz')}

          {basePlanaUrl && opcion(basePlanaUrl, 'Base Plana', 'base-plana')}

          {activosOtUrl && opcion(activosOtUrl, 'Activos OT', 'activos-ot')}

          {folderGroups.map((group) => (
            <div key={group} className={`border-t ${linea}`}>
              {/* El encabezado también es enlace: lleva a la carpeta del grupo */}
              <a
                href={groupFolderUrls[group]}
                target="_blank"
                rel="noreferrer"
                onClick={() => setOpen(false)}
                className={`block px-4 pt-2 pb-1 text-[11px] font-semibold uppercase tracking-wide hover:underline ${suave}`}
              >
                {groupLabels[group]}
              </a>

              <div className="pb-1">
                {getFoldersByGroup(group).map((folder) =>
                  opcion(
                    folder.url,
                    <>
                      <span
                        className={`w-2.5 h-2.5 rounded-sm shrink-0 ${channelColors[folder.channel]}`}
                      />

                      {folder.channel}
                    </>,
                    folder.id,
                  ),
                )}
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  )
}

export default FolderMenu
