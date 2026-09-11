import { ocmRequest, ocmSelect } from './ocm.mjs'

/**
 * Los informes del panel de OCM, leídos desde el servidor.
 *
 * El módulo de Cortes necesita lo mismo que un supervisor saca a mano en
 * `winbpoglobal.ocmsoft.net/supervisor/reports`: la gestión del día, registro a
 * registro, para armar con eso las tablas dinámicas de la planilla. Bajarla del
 * panel y volverla a subir era el paso que este módulo se ahorra.
 *
 * Va sobre el cliente de `ocm.mjs` sin credenciales nuevas: los informes entran
 * por el mismo `POST /OCMAPI/DEV/Select`, con la consulta opaca en `data[0]` y
 * los parámetros sueltos detrás.
 *
 * ## De dónde salen las consultas
 *
 * No hace falta capturarlas del tráfico del panel. El propio Supervisor publica
 * su catálogo de informes en un archivo estático, que se baja sin credenciales:
 *
 *   https://winbpoglobal.ocmsoft.net/supervisor/assets/reports-structure-<hash>.js
 *
 * Ahí está, por informe, su identificador, sus parámetros en orden y la
 * consulta tal cual. El `<hash>` cambia con cada versión del panel: sale del
 * bundle `assets/index-<hash>.js`, que lista todos los chunks.
 *
 * Por eso agregar otro informe es copiar su `query` y sus `params` de ese
 * archivo a la tabla de aquí abajo; no hay que tocar nada más.
 */

/**
 * Los informes que esta aplicación sabe pedir.
 *
 * `params` es el orden en el que OCM los espera, y es el mismo que declara su
 * catálogo. La consulta es una cadena cifrada por OCM: el servidor la reconoce
 * y ejecuta la consulta que representa, así que se copia tal cual y no se
 * puede inventar ni modificar.
 */
export const INFORMES = {
  /**
   * Tipificaciones por asesor.
   *
   * Es el que alimenta los cortes. Devuelve **una fila por gestión** —no un
   * resumen ya sumado—: asesor, fecha con hora, skill, tipo de llamada,
   * tipificación y los tres tiempos. Con eso se arman las dinámicas sin volver
   * a pedirle nada a OCM.
   */
  'tipificaciones-asesor': {
    id: 'encodingsByAgent',
    label: 'Tipificaciones por asesor',
    params: ['idcampaign', 'fromDate', 'toDate'],
    query:
      'UsPWx7EtyGLRhO6FHbrVstYFjOgj4bMOKFKCxNsMR4LHTPGCS+g7A9G0yGVGJqJm9bWMX6oQpjjWrApeNLg5xotO' +
      'm/V2PHbzsbjAUNcCP+r+cQ8flsC+4WBGoAWcR/xyYEagBZxH/HJgRqAFnEf8cvCzRAvLb6tdE3mejt9j3TuQ+nTA' +
      'iqj1CRDjPvxgXOjSQM1ISLslhi5un87Ere/nIkZL2TELWegiYEagBZxH/HJgRqAFnEf8cmBGoAWcR/xy8+/Rf8wV' +
      '/q2UC+wwv/hnpIp8GlCBi5qwq5v57Nx02BwthcOi7XeAWIAeMIeqw5kAJ3+OQ69gEWw+7Se/J5T7Hi8DVkkcysW8' +
      'UG6OdC+xiBg3cntbqHrVzj+IIV6UYt5S',
  },
}

/**
 * Las campañas de OCM, que son lo primero que se elige en cualquier informe.
 *
 * Tiene su propia ruta y no pasa por `/Select`: el cuerpo es un `{}` vacío, y
 * lo único que comparte con lo demás es el gzip y la sesión.
 *
 * Se devuelven solo las activas y ordenadas por nombre, que es como las
 * muestra el panel. La de recuperación es `Recuperacion_hogar`.
 */
export async function listCampaigns() {
  const data = await ocmRequest('/OCMAPI/DEV/GetCampaigns', () => ({}))

  return (Array.isArray(data?.campaigns) ? data.campaigns : [])
    .filter((campaign) => String(campaign.active) === '1')
    .map((campaign) => ({
      id: String(campaign.idcampaign),
      name: String(campaign.campaign),
    }))
    .sort((a, b) => a.name.localeCompare(b.name, 'es'))
}

/** Fecha yyyy-mm-dd; lo que OCM espera en los parámetros de fecha */
function esFecha(value) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(value ?? ''))
}

/**
 * Corre un informe y devuelve sus filas tal como las da OCM.
 *
 * `params` llega por nombre —`{ idcampaign, fromDate, toDate }`— y aquí se
 * ordena como lo pide la consulta. Ir por nombre y no por posición es lo que
 * hace que agregar un informe con otros parámetros no obligue a tocar la ruta
 * ni la pantalla.
 */
export async function runReport(informe, params = {}) {
  const definicion = INFORMES[informe]

  if (!definicion) {
    const error = new Error(`No existe el informe «${informe}».`)
    error.status = 404

    throw error
  }

  const faltan = definicion.params.filter(
    (name) => params[name] === undefined || params[name] === '',
  )

  if (faltan.length > 0) {
    const error = new Error(
      `Al informe «${definicion.label}» le faltan parámetros: ${faltan.join(', ')}.`,
    )
    error.status = 400

    throw error
  }

  // Las fechas se revisan aquí y no en la pantalla: OCM con una fecha mal
  // formada no falla, devuelve vacío, y eso se lee como «no hubo gestión»
  for (const name of definicion.params) {
    if (!name.toLowerCase().includes('date')) continue
    if (esFecha(params[name])) continue

    const error = new Error(
      `La fecha «${name}» tiene que ir como yyyy-mm-dd, y llegó «${params[name]}».`,
    )
    error.status = 400

    throw error
  }

  const rows = await ocmSelect(definicion.query, () =>
    definicion.params.map((name) => String(params[name])),
  )

  return Array.isArray(rows) ? rows : []
}
