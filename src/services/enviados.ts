import type { Channel, SendRecord } from '../data/sends'

/** Lo enviado por un canal —o por uno de sus grupos—, ya resumido */
export interface Resumen {
  /** Mensajes que salieron bien, según lo que reporta la plataforma */
  mensajes: number
  /** Cuántas bases son */
  envios: number
  /** Bases marcadas como listas de las que no se sabe la cantidad */
  sinCantidad: number
}

/** Un canal con su total y el desglose por grupo */
export interface CanalEnviado extends Resumen {
  recuperaciones: Resumen
  out: Resumen
}

/**
 * Suma un montón de envíos.
 *
 * `quantity` es lo que la plataforma reporta como enviado **con éxito**: de
 * 129 destinatarios, los 128 que sí salieron. Sumarla da mensajes, no
 * archivos.
 *
 * Las bases que se marcaron a mano no la traen, y esas se cuentan aparte en
 * vez de sumarlas como cero: si no se dijera, el total se leería como si
 * fueran todas.
 */
export function resumirEnviados(sends: SendRecord[]): Resumen {
  const conCantidad = sends.filter(
    (send) => send.quantity !== null && send.quantity !== undefined,
  )

  return {
    mensajes: conCantidad.reduce(
      (total, send) => total + (send.quantity ?? 0),
      0,
    ),
    envios: sends.length,
    sinCantidad: sends.length - conCantidad.length,
  }
}

/**
 * Lo que salió por un canal, con Recuperaciones y OUT por separado.
 *
 * Se le pasan los envíos ya marcados como listos: la cantidad solo se conoce
 * al marcar —ahí se lee lo que reporta la plataforma— así que sumar los
 * pendientes daría un número inventado.
 */
export function totalEnviado(
  sends: SendRecord[],
  channel: Channel,
): CanalEnviado {
  const delCanal = sends.filter((send) => send.channel === channel)

  return {
    ...resumirEnviados(delCanal),
    recuperaciones: resumirEnviados(
      delCanal.filter((send) => send.group === 'RECUPERACIONES'),
    ),
    out: resumirEnviados(delCanal.filter((send) => send.group === 'OUT')),
  }
}
