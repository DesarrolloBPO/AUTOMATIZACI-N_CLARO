import type { CanalEnviado, Resumen } from '../services/enviados'

interface SentTotalsProps {
  darkMode: boolean
  whatsApp: CanalEnviado
  sms: CanalEnviado
}

function formatNumero(valor: number) {
  return valor.toLocaleString('es-CO')
}

function bases(total: Resumen) {
  return `${formatNumero(total.envios)} ${total.envios === 1 ? 'base' : 'bases'}`
}

/**
 * El número grande de una tarjeta.
 *
 * Cuando ninguna base trae cantidad se pone un guion: un «0» enorme se leería
 * como que no salió nada, cuando lo que pasa es que no se sabe cuánto salió.
 */
function cifra(total: Resumen) {
  if (total.envios === 0) return '—'

  if (total.sinCantidad === total.envios) return '—'

  return formatNumero(total.mensajes)
}

/**
 * Cuántos mensajes salieron por WhatsApp y por SMS, partido por grupo.
 *
 * Va debajo del cuadro de LISTO porque cuenta solo eso: lo marcado como
 * enviado. Un envío pendiente no tiene cantidad —esta se lee cuando se marca,
 * de lo que reporta la plataforma— así que sumarlo daría un número inventado.
 *
 * Lo que se suma es `quantity`, que es lo que **salió bien**: si de 129
 * destinatarios uno falló, ahí van 128. Por eso el número puede quedar por
 * debajo de las filas que tenía la base.
 */
function SentTotals({ darkMode, whatsApp, sms }: SentTotalsProps) {
  const canales = [
    {
      id: 'WhatsApp',
      label: 'WhatsApp enviados',
      color: 'bg-green-500',
      total: whatsApp,
    },
    { id: 'SMS', label: 'SMS enviados', color: 'bg-blue-500', total: sms },
  ]

  const card = darkMode
    ? 'bg-[#111827] border-slate-700'
    : 'bg-white border-slate-200'

  const titulo = darkMode ? 'text-white' : 'text-slate-900'
  const suave = darkMode ? 'text-slate-400' : 'text-slate-500'
  const texto = darkMode ? 'text-slate-200' : 'text-slate-700'
  const linea = darkMode ? 'border-slate-700' : 'border-slate-200'

  return (
    <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
      {canales.map(({ id, label, color, total }) => {
        const grupos = [
          { nombre: 'Recuperaciones', resumen: total.recuperaciones },
          { nombre: 'OUT Hogar', resumen: total.out },
        ]

        return (
          <div key={id} className={`border rounded-xl px-5 py-4 ${card}`}>

            <div className="flex items-center gap-2">
              <span className={`w-2.5 h-2.5 rounded-sm shrink-0 ${color}`} />

              <p className={`text-sm ${suave}`}>{label}</p>
            </div>

            {/* El total del canal, que es la suma de los dos grupos */}
            <p className={`mt-1 text-3xl font-bold tabular-nums ${titulo}`}>
              {cifra(total)}
            </p>

            <p className={`mt-1 text-xs ${suave}`}>
              {total.envios === 0
                ? 'Todavía no hay envíos marcados como listos.'
                : total.sinCantidad === total.envios
                  ? `${bases(total)} sin cantidad conocida: la plataforma no reportó cuántos mensajes salieron.`
                  : `En ${bases(total)}.`}

              {/* Sin esto, un total corto se leería como si fueran todas */}
              {total.sinCantidad > 0 &&
                total.sinCantidad !== total.envios &&
                ` ${formatNumero(total.sinCantidad)} sin cantidad conocida, así que no ${
                  total.sinCantidad === 1 ? 'entra' : 'entran'
                } en la suma.`}
            </p>

            {/* El desglose por grupo, que es lo que se mira de verdad */}
            <div
              className={`mt-3 pt-3 border-t grid grid-cols-2 gap-3 ${linea}`}
            >
              {grupos.map(({ nombre, resumen }) => (
                <div key={nombre}>
                  <p
                    className={`text-[11px] uppercase tracking-wide font-semibold ${suave}`}
                  >
                    {nombre}
                  </p>

                  <p
                    className={`mt-0.5 text-xl font-semibold tabular-nums ${
                      resumen.envios === 0 ? suave : texto
                    }`}
                  >
                    {cifra(resumen)}
                  </p>

                  <p className={`text-[11px] ${suave}`}>
                    {resumen.envios === 0 ? 'Sin envíos' : bases(resumen)}
                  </p>
                </div>
              ))}
            </div>

          </div>
        )
      })}
    </div>
  )
}

export default SentTotals
