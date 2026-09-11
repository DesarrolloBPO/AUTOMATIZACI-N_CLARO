/**
 * Carpetas de SharePoint de las que se leen las bases.
 *
 * Mantener en sync con src/data/sharepointFolders.ts, que arma los enlaces
 * que se muestran en la interfaz. Aquí viven las rutas que consume Graph.
 */

export const SHAREPOINT_HOSTNAME =
  process.env.VITE_SHAREPOINT_HOSTNAME ?? 'bpoglobalservices.sharepoint.com'

export const SHAREPOINT_SITE_PATH =
  process.env.VITE_SHAREPOINT_SITE_PATH ?? '/sites/ClaroRecuperaciones'

const LIBRARY_NAME = 'Documentos compartidos'

/** Ruta base dentro de la biblioteca */
const BASE_DRIVE_PATH = '6. BASES DE DATOS/Base Enviada a Operación'

/**
 * Carpeta de las bases planas, de donde salen los archivos que RPA Excel
 * divide en RPA1, RPA2… y los que después vuelve a unir. No cuelga de
 * BASE_DRIVE_PATH: es otra rama de «6. BASES DE DATOS».
 */
export const FLAT_BASE_PATH = '6. BASES DE DATOS/Base Plana'

/**
 * La otra carpeta de la que salen bases para repartir: el consolidado de
 * «Activos OT». Se lee igual que la de bases planas —de ahí se toma lo que RPA
 * Excel divide, y ahí vuelve lo unido— y tampoco cuelga de BASE_DRIVE_PATH.
 */
export const ACTIVOS_OT_PATH =
  '6. BASES DE DATOS/Consolidado/Base activos/Activos OT'

const VIEW_ID = '71a300db-69b3-4d0b-8354-ed99bb1a587f'

/** Nombre de la carpeta contenedora de cada grupo */
const groupFolders = {
  RECUPERACIONES: 'RECUPERACIONES',
  OUT: 'OUT Hogar',
}

/**
 * Nombres reales de las carpetas, tal cual aparecen en SharePoint.
 * "Whastapp Recuperaciones" está mal escrito en el sitio y solo funciona
 * con esa grafía; en OUT sí es "Whatsapp".
 */
const channelFolders = {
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

const groups = ['RECUPERACIONES', 'OUT']
const channels = ['Voice', 'SMS', 'Blaster', 'WhatsApp']

/** Enlace a la vista de biblioteca, para abrir la carpeta en el navegador */
function buildFolderUrl(path) {
  const site = `https://${SHAREPOINT_HOSTNAME}${SHAREPOINT_SITE_PATH}`

  return (
    `${site}/Documentos%20compartidos/Forms/AllItems.aspx` +
    `?id=${encodeURIComponent(path)}&viewid=${VIEW_ID}`
  )
}

/** Enlace a la carpeta de bases planas, para abrirla desde la interfaz */
export const FLAT_BASE_URL = buildFolderUrl(
  `${SHAREPOINT_SITE_PATH}/${LIBRARY_NAME}/${FLAT_BASE_PATH}`,
)

/** Enlace a la carpeta de Activos OT */
export const ACTIVOS_OT_URL = buildFolderUrl(
  `${SHAREPOINT_SITE_PATH}/${LIBRARY_NAME}/${ACTIVOS_OT_PATH}`,
)

/** Las 8 carpetas de canal: 4 canales x 2 grupos */
export const folders = groups.flatMap((group) =>
  channels.map((channel) => {
    const name = channelFolders[group][channel]
    const drivePath = `${BASE_DRIVE_PATH}/${groupFolders[group]}/${name}`

    return {
      id: `${group}-${channel}`,
      group,
      channel,
      name,
      drivePath,
      url: buildFolderUrl(
        `${SHAREPOINT_SITE_PATH}/${LIBRARY_NAME}/${drivePath}`,
      ),
    }
  }),
)
