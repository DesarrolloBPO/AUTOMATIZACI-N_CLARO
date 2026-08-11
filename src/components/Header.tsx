import React from 'react';

interface HeaderProps {
  darkMode: boolean;
  toggleDarkMode: () => void;
}

function Header({ darkMode, toggleDarkMode }: HeaderProps) {
  return (
    <header className="bg-[#0f172a] border-b border-slate-800/60 px-8 py-4 flex items-center justify-between transition-colors duration-300">

      {/* Sección Izquierda: Ícono + Título */}
      <div className="flex items-center gap-4">
        <div className="flex items-center justify-center p-3 rounded-2xl bg-slate-800/40 border border-slate-700/60 shadow-inner">
          <svg className="w-6 h-6 text-blue-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
            <rect x="3" y="12" width="4" height="8" rx="2" />
            <rect x="10" y="8" width="4" height="12" rx="2" />
            <rect x="17" y="4" width="4" height="16" rx="2" />
          </svg>
        </div>

        <div>
          <h2 className="text-lg font-bold text-white tracking-tight">
            Automatización <span className="text-blue-500">de Reportes</span>
          </h2>

          <p className="text-xs text-slate-400 font-medium">
            Monitoreo de Actividad SharePoint Mensajes
          </p>
        </div>
      </div>

      {/* Sección Derecha: Botón de Modo + Usuario */}
      <div className="flex items-center gap-5">

        {/* Botón Switch Modo Oscuro / Claro */}
        <button
          type="button"
          onClick={toggleDarkMode}
          title={darkMode ? "Cambiar a Modo Claro" : "Cambiar a Modo Oscuro"}
          className="p-2.5 rounded-xl bg-slate-800/60 border border-slate-700/50 text-slate-300 hover:text-white hover:bg-slate-700/60 transition-all duration-200 cursor-pointer"
        >
          {darkMode ? (
            /* Ícono Sol */
            <svg className="w-5 h-5 text-amber-400" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 3v1m0 16v1m9-9h-1M4 12H3m15.364 6.364l-.707-.707M6.343 6.343l-.707-.707m12.728 0l-.707.707M6.343 17.657l-.707.707M6.343 17.657l-.707.707M16 12a4 4 0 11-8 0 4 4 0 018 0z" />
            </svg>
          ) : (
            /* Ícono Luna */
            <svg className="w-5 h-5 text-indigo-300" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M20.354 15.354A9 9 0 018.646 3.646 9.003 9.003 0 0012 21a9.003 9.003 0 008.354-5.646z" />
            </svg>
          )}
        </button>

        {/* Separador vertical */}
        <div className="w-px h-6 bg-slate-800"></div>

        {/* Datos de Usuario con Avatar Interactivo */}
        <div className="flex items-center gap-3 group cursor-pointer">
          <div className="text-right">
            <p className="text-sm font-semibold text-white tracking-tight transition-colors group-hover:text-blue-400">
              Santiago Torres
            </p>

            <p className="text-xs text-slate-400 font-medium">
              Administrador
            </p>
          </div>

          {/* Contenedor del Avatar con zoom y halo de luz */}
          <div className="relative">
            <div className="w-9 h-9 rounded-full bg-gradient-to-tr from-blue-600 to-indigo-500 text-white flex items-center justify-center text-xs font-bold shadow-md shadow-blue-600/30 transition-all duration-300 ease-out group-hover:scale-110 group-hover:ring-4 group-hover:ring-blue-500/40 group-hover:shadow-lg group-hover:shadow-blue-500/50">
              ST
            </div>

            {/* Badge de "En línea" con pulso */}
            <span className="absolute bottom-0 right-0 w-2.5 h-2.5 bg-emerald-500 border-2 border-[#0f172a] rounded-full">
              <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-emerald-400 opacity-75"></span>
            </span>
          </div>
        </div>

      </div>

    </header>
  );
}

export default Header;