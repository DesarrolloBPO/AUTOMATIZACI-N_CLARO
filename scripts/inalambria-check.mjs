/**
 * Diagnóstico de la conexión con Inalambria.
 *
 *   npm run check:sms
 *
 * Responde una sola pregunta: ¿el servidor puede leer el historial de SMS, que
 * es de donde sale la hora real de cada envío?
 *
 * ## Por qué ya no mira la API key
 *
 * Durante un tiempo esto revisaba la llave `sk_live_…` y su endpoint
 * `/v1/messages/history`. Ese camino no lleva a ninguna parte: ese endpoint
 * **solo lista lo enviado POR una API key**, y los envíos de la operación se
 * hacen desde el panel, así que siempre responde `total: 0` — con cualquier
 * llave y en cualquier cuenta. Se comprobó a fondo: la llave era válida, tenía
 * el permiso y estaba en la cuenta correcta (el saldo del API coincidía con el
 * del panel), y aun así el historial salía vacío.
 *
 * Lo que sí funciona es entrar como entra el panel y preguntarle a su propio
 * backend. Eso es lo que se revisa aquí.
 */

import { checkInalambriaConfig, listSmsSends } from '../server/inalambria.mjs'

const faltan = checkInalambriaConfig()

if (faltan.length > 0) {
  console.log(`✗ Falta configurar el .env: ${faltan.join(', ')}`)
  console.log()
  console.log('  INALAMBRIA_SESSION es la sesión del panel, copiada del')
  console.log('  navegador: el panel no acepta correo y contraseña, solo')
  console.log('  passkey y cuentas de Google, Microsoft o Facebook.')
  console.log('  Con el panel abierto: F12 -> Application -> Cookies ->')
  console.log('  `sb-<proyecto>-auth-token`, y se copia el valor completo.')
  console.log()
  console.log('  INALAMBRIA_SUPABASE_KEY es la llave pública del cliente (la')
  console.log('  misma que manda el navegador de cualquiera al abrir el panel).')

  process.exit(1)
}

console.log('Entrando al panel de Inalambria…\n')

let envios

try {
  envios = await listSmsSends()
} catch (error) {
  console.log(`✗ ${error.message}`)

  if (error.status === 503) {
    console.log('\n  Revisa el correo y la contraseña del panel en el .env.')
  } else {
    console.log('\n  La sesión se abrió pero el panel no entregó el historial.')
    console.log('  Puede que Inalambria haya cambiado su backend: en ese caso')
    console.log('  hay que volver a mirar qué pide la pantalla de Historial y')
    console.log('  ajustar `trpc()` en server/inalambria.mjs.')
  }

  process.exit(1)
}

if (envios.length === 0) {
  console.log('✓ La sesión sirve, pero la cuenta no tiene envíos todavía.')
  console.log('  Si el panel sí muestra envíos, revisa que la sesión sea la')
  console.log('  del usuario que los hace (arriba a la izquierda el panel')
  console.log('  muestra el espacio de trabajo: Personal o un equipo).')

  process.exit(0)
}

console.log(`✓ La sesión sirve y el historial llegó: ${envios.length} envíos.\n`)
console.log('Los últimos, como los va a ver el seguimiento:\n')

for (const envio of envios.slice(0, 5)) {
  const cuando = `${envio.date} ${envio.time}`
  const salieron = `${envio.successCount}/${envio.total}`
  const fallidos = envio.errorCount > 0 ? `  ${envio.errorCount} fallidos` : ''

  console.log(
    `  ${cuando}  ${salieron.padStart(9)} mensajes  ${
      envio.finished ? 'enviado' : envio.status
    }${fallidos}`,
  )
}

console.log('\nCon esto los SMS ya deberían pasar solos a LISTO.')
