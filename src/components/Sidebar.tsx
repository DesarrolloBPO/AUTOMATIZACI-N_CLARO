function Sidebar() {
  return (
    <aside className="w-64 min-h-screen bg-[#0f172a] text-slate-300 p-4 border-r border-slate-800/60 shadow-lg">

      {/* Logo */}
      <div className="flex justify-center mb-6">
        <img
          src="/bpo.png"
          alt="Claro BPO"
          className="w-40 h-auto object-contain"
        />
      </div>

      {/* Nombre del sistema */}
      <div className="mb-8 text-center">
        <p className="text-xs text-slate-400 font-medium tracking-wide">
          Monitoreo SharePoint
        </p>
      </div>

      {/* Menú */}
      <nav className="space-y-2">

        {/* Dashboard (Activo) */}
        <button
          className="
            w-full
            text-left
            px-4
            py-3
            rounded-xl
            bg-blue-600
            text-white
            font-medium
            shadow-md
            shadow-blue-600/20
            transition-all
            duration-200
            ease-out
            hover:bg-blue-500
            hover:translate-x-1
          "
        >
          Dashboard
        </button>

        {/* Documentos */}
        <button
          className="
            w-full
            text-left
            px-4
            py-3
            rounded-xl
            text-slate-400
            bg-transparent
            font-medium
            transition-all
            duration-200
            ease-out
            hover:bg-slate-800/50
            hover:text-slate-200
            hover:translate-x-1
          "
        >
          Documentos
        </button>

        {/* Historial */}
        <button
          className="
            w-full
            text-left
            px-4
            py-3
            rounded-xl
            text-slate-400
            bg-transparent
            font-medium
            transition-all
            duration-200
            ease-out
            hover:bg-slate-800/50
            hover:text-slate-200
            hover:translate-x-1
          "
        >
          Historial
        </button>

        {/* Errores */}
        <button
          className="
            w-full
            text-left
            px-4
            py-3
            rounded-xl
            text-slate-400
            bg-transparent
            font-medium
            transition-all
            duration-200
            ease-out
            hover:bg-slate-800/50
            hover:text-slate-200
            hover:translate-x-1
          "
        >
          Errores
        </button>

      </nav>

    </aside>
  )
}

export default Sidebar;