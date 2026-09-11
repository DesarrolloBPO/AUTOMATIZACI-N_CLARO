import { useState } from 'react'

import {
  folderGroups,
  groupLabels,
  groupFolderUrls,
  getFoldersByGroup,
} from '../data/sharepointFolders'
import type { FolderChannel } from '../data/sharepointFolders'
import type { DriveItem } from '../services/graph'
import type { SharePointStatus } from '../hooks/useSharePoint'

/** Colores por canal, iguales a los de las carpetas en SharePoint */
const channelColors: Record<FolderChannel, string> = {
  Voice: 'bg-purple-500',
  SMS: 'bg-blue-500',
  Blaster: 'bg-orange-500',
  WhatsApp: 'bg-green-500',
}

interface SharePointFoldersProps {
  status: SharePointStatus
  error: string | null
  filesByFolder: Record<string, DriveItem[]>
  folderErrors: Record<string, string>
  lastSync: Date | null
  onRefresh: () => void
}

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

function formatDate(value: string) {
  return new Date(value).toLocaleString('es-CO', {
    dateStyle: 'short',
    timeStyle: 'short',
  })
}

function SharePointFolders({
  status,
  error,
  filesByFolder,
  folderErrors,
  lastSync,
  onRefresh,
}: SharePointFoldersProps) {
  const [openFolder, setOpenFolder] = useState<string | null>(null)

  const isBusy = status === 'loading'

  return (
    <div className="bg-white dark:bg-[#111827] border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden">
      <div className="px-5 py-4 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-start justify-between gap-3">
        <div>
          <h2 className="font-semibold text-slate-800 dark:text-slate-100">
            Carpetas en SharePoint
          </h2>

          <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
            {lastSync
              ? `Actualizado ${lastSync.toLocaleTimeString('es-CO')}`
              : 'Bases enviadas a operación, por grupo y canal'}
          </p>
        </div>

        <button
          onClick={onRefresh}
          disabled={isBusy}
          className="px-4 py-2 text-sm font-medium rounded-lg border border-slate-300 dark:border-slate-700 text-slate-700 dark:text-slate-200 hover:bg-slate-50 dark:hover:bg-slate-800/60 disabled:opacity-50"
        >
          {isBusy ? 'Leyendo carpetas…' : 'Actualizar'}
        </button>
      </div>

      {/* Error general */}
      {error && (
        <div className="px-5 py-3 bg-red-50 dark:bg-red-950/40 border-b border-red-100 dark:border-red-900/60 text-sm text-red-700 dark:text-red-300">
          {error}
        </div>
      )}

      <div className="grid grid-cols-1 md:grid-cols-2 gap-px bg-slate-200 dark:bg-slate-700">
        {folderGroups.map((group) => (
          <div key={group} className="bg-white dark:bg-[#111827] p-5">

            {/* Carpeta contenedora del grupo */}
            <a
              href={groupFolderUrls[group]}
              target="_blank"
              rel="noreferrer"
              className="text-sm font-semibold text-slate-800 dark:text-slate-100 hover:text-blue-700 hover:underline"
            >
              {groupLabels[group]}
            </a>

            {/* Carpetas de canal */}
            <ul className="mt-3 space-y-1">
              {getFoldersByGroup(group).map((folder) => {
                const files = filesByFolder[folder.id]
                const folderError = folderErrors[folder.id]
                const isOpen = openFolder === folder.id

                return (
                  <li key={folder.id}>
                    <div className="flex items-center gap-2">
                      {/* Enlace directo a la carpeta en SharePoint */}
                      <a
                        href={folder.url}
                        target="_blank"
                        rel="noreferrer"
                        title={folder.name}
                        className="flex flex-1 min-w-0 items-center gap-3 px-3 py-2 -mx-1 rounded-lg hover:bg-slate-50 dark:hover:bg-slate-800/60 transition-colors"
                      >
                        <span
                          className={`w-2.5 h-2.5 rounded-sm shrink-0 ${channelColors[folder.channel]}`}
                        />

                        <span className="text-sm font-medium text-slate-700 dark:text-slate-200">
                          {folder.channel}
                        </span>

                        <span className="text-xs text-slate-400 dark:text-slate-500 truncate">
                          {folder.name}
                        </span>
                      </a>

                      {/* Contenido leído por Graph */}
                      {folderError ? (
                        <span
                          title={folderError}
                          className="text-xs text-red-600 dark:text-red-400 shrink-0"
                        >
                          error
                        </span>
                      ) : files ? (
                        <button
                          onClick={() =>
                            setOpenFolder(isOpen ? null : folder.id)
                          }
                          className="shrink-0 text-xs font-medium text-blue-700 dark:text-blue-300 hover:underline"
                        >
                          {files.length} {files.length === 1 ? 'archivo' : 'archivos'}
                        </button>
                      ) : null}
                    </div>

                    {/* Listado de archivos de la carpeta */}
                    {isOpen && files && (
                      <ul className="mt-1 mb-2 ml-6 border-l border-slate-200 dark:border-slate-800 pl-3 space-y-1">
                        {files.slice(0, 25).map((file) => (
                          <li key={file.id}>
                            <a
                              href={file.webUrl}
                              target="_blank"
                              rel="noreferrer"
                              className="block py-1 hover:bg-slate-50 dark:hover:bg-slate-800/60 rounded px-2 -mx-2"
                            >
                              <span className="block text-xs text-slate-700 dark:text-slate-200 truncate">
                                {file.name}
                              </span>

                              <span className="block text-[11px] text-slate-400 dark:text-slate-500">
                                {formatDate(file.lastModifiedDateTime)}
                                {file.size ? ` · ${formatSize(file.size)}` : ''}
                              </span>
                            </a>
                          </li>
                        ))}

                        {files.length === 0 && (
                          <li className="py-1 text-xs text-slate-400 dark:text-slate-500">
                            La carpeta está vacía.
                          </li>
                        )}

                        {files.length > 25 && (
                          <li className="py-1 text-[11px] text-slate-400 dark:text-slate-500">
                            Mostrando 25 de {files.length}. Abre la carpeta en
                            SharePoint para ver el resto.
                          </li>
                        )}
                      </ul>
                    )}
                  </li>
                )
              })}
            </ul>

          </div>
        ))}
      </div>
    </div>
  )
}

export default SharePointFolders
