type HeaderProps = {
  darkMode: boolean
  toggleDarkMode: () => void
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

function Header({ darkMode, toggleDarkMode }: HeaderProps) {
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

      {/* Interruptor de tema: sol a la izquierda, luna a la derecha, y el botón
          deslizante encima del que está activo */}
      <button
        onClick={toggleDarkMode}
        role="switch"
        aria-checked={darkMode}
        aria-label={darkMode ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro'}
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
    </header>
  )
}

export default Header
