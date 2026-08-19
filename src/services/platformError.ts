/**
 * La plataforma del canal no está configurada en el servidor.
 *
 * Va aparte de los demás errores porque no es una falla: es el estado normal
 * mientras no haya credenciales. Un envío de un canal sin plataforma se marca
 * con la hora del marcado, igual que Voice o Blaster, y sin avisar nada — que
 * es como funcionaba la aplicación antes de conectar las plataformas.
 */
export class PlatformNotConfiguredError extends Error {}
