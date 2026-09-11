import FolderMenu from './FolderMenu'

type HeaderProps = {
  darkMode: boolean
  toggleDarkMode: () => void
  /** Archivos que entraron y nadie ha mirado todavía */
  unread: number
  /** Lleva al módulo de Novedades */
  onOpenNovedades: () => void
  /** La carpeta de bases planas, para el menú de SharePoint */
  basePlanaUrl?: string | null
  /** El consolidado de «Activos OT», por lo mismo */
  activosOtUrl?: string | null
}

/** Campana de los avisos, del mismo trazo que el sol y la luna */
function BellIcon({ className = '' }: { className?: string }) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M18 8a6 6 0 0 0-12 0c0 7-3 9-3 9h18s-3-2-3-9" />
      <path d="M13.73 21a2 2 0 0 1-3.46 0" />
    </svg>
  )
}

/** Sol y luna para el interruptor de tema, sin depender de una librería de iconos */
function SunIcon({ className = '' }: { className?: string }) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <circle cx="12" cy="12" r="4" />
      <path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41" />
    </svg>
  )
}

function MoonIcon({ className = '' }: { className?: string }) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z" />
    </svg>
  )
}

function Header({
  darkMode,
  toggleDarkMode,
  unread,
  onOpenNovedades,
  basePlanaUrl,
  activosOtUrl,
}: HeaderProps) {
  return (
    <header
      className={`h-16 border-b flex items-center justify-between px-8 transition-colors duration-300 ${
        darkMode
          ? 'border-slate-700 bg-[#111827]'
          : 'border-slate-200 bg-white'
      }`}
    >
      {/* Información de la aplicación */}
      <div>
        <h2
          className={`text-lg font-semibold transition-colors duration-300 ${
            darkMode ? 'text-white' : 'text-slate-800'
          }`}
        >
          Claro Automatización
        </h2>

        <p
          className={`text-xs transition-colors duration-300 ${
            darkMode ? 'text-slate-400' : 'text-slate-500'
          }`}
        >
          Monitoreo de actividad SharePoint Mensajes
        </p>
      </div>

      <div className="flex items-center gap-4">

        {/* Atajo a las carpetas de SharePoint. Va aquí y no dentro de un
            módulo para tenerlo a mano en todos: el encabezado se pinta una
            sola vez, por fuera de la página que esté abierta */}
        <FolderMenu
          darkMode={darkMode}
          basePlanaUrl={basePlanaUrl}
          activosOtUrl={activosOtUrl}
        />

        {/* Campana: cuántos archivos entraron sin que nadie los mire */}
        <button
          onClick={onOpenNovedades}
          aria-label={
            unread
              ? `${unread} archivos nuevos en SharePoint`
              : 'Ver novedades de SharePoint'
          }
          title={
            unread
              ? `${unread} ${unread === 1 ? 'archivo nuevo' : 'archivos nuevos'}`
              : 'Sin novedades'
          }
          className={`relative h-9 w-9 flex items-center justify-center rounded-full transition-colors ${
            darkMode
              ? 'text-slate-400 hover:text-white hover:bg-slate-800'
              : 'text-slate-500 hover:text-slate-800 hover:bg-slate-100'
          }`}
        >
          <BellIcon className="h-5 w-5" />

          {unread > 0 && (
            <span
              className={`absolute -top-0.5 -right-0.5 min-w-[18px] h-[18px] px-1 flex items-center justify-center rounded-full bg-blue-600 text-white text-[10px] font-bold tabular-nums ring-2 ${
                darkMode ? 'ring-[#111827]' : 'ring-white'
              }`}
            >
              {unread > 99 ? '99+' : unread}
            </span>
          )}
        </button>

        {/* Interruptor de tema: sol a la izquierda, luna a la derecha, y el
            botón deslizante encima del que está activo */}
        <button
          onClick={toggleDarkMode}
          role="switch"
          aria-checked={darkMode}
          aria-label={
            darkMode ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro'
          }
          title={darkMode ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro'}
          className={`relative flex items-center gap-2 h-9 w-[72px] rounded-full px-2 transition-colors duration-300 ${
            darkMode ? 'bg-slate-800' : 'bg-slate-200'
          }`}
        >
          {/* Botón que se desliza */}
          <span
            className={`absolute top-1 h-7 w-7 rounded-full bg-blue-600 shadow-md transition-all duration-300 ease-in-out ${
              darkMode ? 'left-[38px]' : 'left-1'
            }`}
          />

          {/* Sol: se resalta en modo claro */}
          <SunIcon
            className={`relative z-10 h-4 w-4 transition-colors duration-300 ${
              darkMode ? 'text-slate-500' : 'text-white'
            }`}
          />

          {/* Luna: se resalta en modo oscuro */}
          <MoonIcon
            className={`relative z-10 ml-auto h-4 w-4 transition-colors duration-300 ${
              darkMode ? 'text-white' : 'text-slate-400'
            }`}
          />
        </button>

      </div>
    </header>
  )
}

export default Header
