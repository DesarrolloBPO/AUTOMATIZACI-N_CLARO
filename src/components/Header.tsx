type HeaderProps = {
  darkMode: boolean
  toggleDarkMode: () => void
}

function Header({ darkMode, toggleDarkMode }: HeaderProps) {
  return (
    <header
      className={`h-16 border-b flex items-center justify-between px-8 transition-all duration-300 ${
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

      <div className="flex items-center gap-5">

        {/* Botón modo oscuro */}
        <button
          onClick={toggleDarkMode}
          className={`relative w-12 h-6 rounded-full transition-all duration-500 ease-in-out ${
            darkMode ? 'bg-blue-700' : 'bg-blue-500'
          }`}
          title={
            darkMode
              ? 'Cambiar a modo claro'
              : 'Cambiar a modo oscuro'
          }
        >
          <span
            className={`absolute top-1 w-4 h-4 rounded-full bg-white shadow-md transition-all duration-500 ease-in-out ${
              darkMode ? 'left-7' : 'left-1'
            }`}
          />
        </button>

        {/* Usuario */}
        <div className="text-right">
          <p
            className={`text-sm font-medium transition-colors duration-300 ${
              darkMode ? 'text-white' : 'text-slate-800'
            }`}
          >
            Santiago Torres
          </p>

          <p
            className={`text-xs transition-colors duration-300 ${
              darkMode ? 'text-slate-400' : 'text-slate-500'
            }`}
          >
            Administrador
          </p>
        </div>

        {/* Avatar animado */}
        <div className="relative group">

          {/* Anillo exterior animado */}
          <div
            className={`absolute -inset-1 rounded-full opacity-0 group-hover:opacity-100 transition-all duration-500 ${
              darkMode
                ? 'bg-blue-500'
                : 'bg-blue-400'
            }`}
          />

          {/* Avatar */}
          <div
            className={`relative w-9 h-9 rounded-full text-white flex items-center justify-center font-semibold cursor-pointer transition-all duration-500 ease-in-out group-hover:scale-110 group-hover:rotate-6 ${
              darkMode
                ? 'bg-blue-700 shadow-lg shadow-blue-900/40'
                : 'bg-blue-600 shadow-md'
            }`}
          >
            ST
          </div>

        </div>

      </div>
    </header>
  )
}

export default Header