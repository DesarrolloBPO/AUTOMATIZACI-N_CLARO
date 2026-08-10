function Sidebar() {
  return (
    <aside className="w-64 min-h-screen bg-slate-950 text-white p-5">
      <div className="mb-8">
        <h1 className="text-xl font-bold"> Control Claro</h1>
        <p className="text-xs text-slate-400 mt-1">
          SharePoint Monitoreo
        </p>
      </div>

      <nav className="space-y-2">
        <button className="w-full text-left px-4 py-3 rounded-lg bg-blue-600">
          Dashboard
        </button>

        <button className="w-full text-left px-4 py-3 rounded-lg text-slate-300 hover:bg-slate-800">
          Documentos
        </button>

        <button className="w-full text-left px-4 py-3 rounded-lg text-slate-300 hover:bg-slate-800">
          Historial
        </button>

        <button className="w-full text-left px-4 py-3 rounded-lg text-slate-300 hover:bg-slate-800">
          Errores
        </button>
      </nav>
    </aside>
  )
}

export default Sidebar
