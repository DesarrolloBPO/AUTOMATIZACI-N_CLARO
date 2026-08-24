export type FolderChannel = 'Voice' | 'SMS' | 'Blaster' | 'WhatsApp'

export type FolderGroup = 'RECUPERACIONES' | 'OUT'

export interface SharePointFolder {
  id: string
  channel: FolderChannel
  group: FolderGroup
  /** Nombre exacto de la carpeta en SharePoint */
  name: string
  /** Ruta relativa al servidor, tal como la espera el parámetro id */
  path: string
  /** Ruta relativa a la raíz de la biblioteca, la que usa Microsoft Graph */
  drivePath: string
  url: string
}

/** Host y sitio, lo que Graph necesita para resolver el siteId */
export const SHAREPOINT_HOSTNAME =
  import.meta.env.VITE_SHAREPOINT_HOSTNAME ?? 'bpoglobalservices.sharepoint.com'

export const SHAREPOINT_SITE_PATH =
  import.meta.env.VITE_SHAREPOINT_SITE_PATH ?? '/sites/ClaroRecuperaciones'

const SITE_URL = `https://${SHAREPOINT_HOSTNAME}${SHAREPOINT_SITE_PATH}`

const LIBRARY_NAME = 'Documentos compartidos'

const LIBRARY_PATH = `${SHAREPOINT_SITE_PATH}/${LIBRARY_NAME}`

/** Ruta base dentro de la biblioteca, sin el prefijo del sitio */
export const BASE_DRIVE_PATH = '6. BASES DE DATOS/Base Enviada a Operación'

const BASE_PATH = `${LIBRARY_PATH}/${BASE_DRIVE_PATH}`

const VIEW_ID = '71a300db-69b3-4d0b-8354-ed99bb1a587f'

/** Construye la URL de la vista de biblioteca para una ruta de carpeta */
function buildFolderUrl(path: string) {
  const id = encodeURIComponent(path)

  return `${SITE_URL}/Documentos%20compartidos/Forms/AllItems.aspx?id=${id}&viewid=${VIEW_ID}`
}

/** Nombre de la carpeta contenedora de cada grupo */
const groupFolders: Record<FolderGroup, string> = {
  RECUPERACIONES: 'RECUPERACIONES',
  OUT: 'OUT Hogar',
}

/**
 * Nombres reales de las carpetas en SharePoint.
 * Se escriben tal cual aparecen en el sitio: "Whastapp Recuperaciones"
 * está mal escrito en SharePoint y el enlace solo funciona con esa grafía.
 */
const channelFolders: Record<
  FolderGroup,
  Record<FolderChannel, string>
> = {
  RECUPERACIONES: {
    Voice: 'Voice Recuperaciones - OCM',
    SMS: 'SMS Recuperaciones',
    Blaster: 'BLASTER Recuperaciones - OCM',
    WhatsApp: 'Whastapp Recuperaciones',
  },
  OUT: {
    Voice: 'Voice OUT',
    SMS: 'SMS OUT',
    Blaster: 'BLASTER OUT',
    WhatsApp: 'Whatsapp OUT',
  },
}

export const folderGroups: FolderGroup[] = ['RECUPERACIONES', 'OUT']

export const folderChannels: FolderChannel[] = [
  'Voice',
  'SMS',
  'Blaster',
  'WhatsApp',
]

/** Etiqueta legible de cada grupo */
export const groupLabels: Record<FolderGroup, string> = {
  RECUPERACIONES: 'Recuperaciones',
  OUT: 'OUT Hogar',
}

/** La carpeta que contiene todo: Base Enviada a Operación */
export const BASE_FOLDER_URL = buildFolderUrl(BASE_PATH)

/** Carpetas contenedoras: Base Enviada a Operación / <grupo> */
export const groupFolderUrls: Record<FolderGroup, string> =
  Object.fromEntries(
    folderGroups.map((group) => [
      group,
      buildFolderUrl(`${BASE_PATH}/${groupFolders[group]}`),
    ]),
  ) as Record<FolderGroup, string>

/** Las 8 carpetas de canal: 4 canales x 2 grupos */
export const sharePointFolders: SharePointFolder[] =
  folderGroups.flatMap((group) =>
    folderChannels.map((channel) => {
      const name = channelFolders[group][channel]
      const drivePath = `${BASE_DRIVE_PATH}/${groupFolders[group]}/${name}`
      const path = `${LIBRARY_PATH}/${drivePath}`

      return {
        id: `${group}-${channel}`,
        channel,
        group,
        name,
        path,
        drivePath,
        url: buildFolderUrl(path),
      }
    }),
  )

/** Carpetas de un grupo, en el orden de folderChannels */
export function getFoldersByGroup(group: FolderGroup) {
  return sharePointFolders.filter((folder) => folder.group === group)
}
