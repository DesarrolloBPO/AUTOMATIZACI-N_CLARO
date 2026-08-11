function Header() {
  return (
    <header className="h-16 border-b border-slate-200 bg-white flex items-center justify-between px-8">
        <div>
        <h2 className="text-lg font-semibold text-slate-800">
          Claro Automatización
          </h2>
        <p className="text-xs text-slate-500">
          Monitoreo de actividad SharePoint Mensajes
          </p>
        </div>

      <div className="flex items-center gap-3">
          <div className="text-right">
          <p className="text-sm font-medium text-slate-800">
              Santiago Torres
            </p>
          <p className="text-xs text-slate-500">
              Administrador
            </p>
          </div>

        <div className="w-9 h-9 rounded-full bg-blue-600 text-white flex items-center justify-center font-semibold">
              ST
            </div>
      </div>
    </header>
  )
}

export default Header