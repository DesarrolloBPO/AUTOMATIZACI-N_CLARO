/** Las pantallas que tiene la aplicación */
export type Page = 'dashboard' | 'rpa-excel' | 'tipificaciones'

const pages: { id: Page; label: string }[] = [
  { id: 'dashboard', label: 'Dashboard' },
  { id: 'rpa-excel', label: 'RPA Excel' },
  { id: 'tipificaciones', label: 'Tipificaciones' },
]

interface SidebarProps {
  page: Page
  onNavigate: (page: Page) => void
}

/**
 * Menú lateral fijo.
 *
 * Ocupa todo el alto y tiene su propio scroll, así que no se mueve cuando se
 * recorre la lista de envíos. shrink-0 evita que lo aplaste una tabla ancha.
 */
function Sidebar({ page, onNavigate }: SidebarProps) {
  return (
    <aside className="w-64 shrink-0 h-full overflow-y-auto bg-[#0f172a] text-slate-300 p-4 border-r border-slate-800/60 shadow-lg">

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
        {pages.map((item) => (
          <button
            key={item.id}
            onClick={() => onNavigate(item.id)}
            className={`
              w-full
              text-left
              px-4
              py-3
              rounded-xl
              font-medium
              transition-all
              duration-200
              ease-out
              hover:translate-x-1
              ${
                page === item.id
                  ? 'bg-blue-600 text-white shadow-md shadow-blue-600/20 hover:bg-blue-500'
                  : 'text-slate-300 hover:bg-slate-800/60 hover:text-white'
              }
            `}
          >
            {item.label}
          </button>
        ))}
      </nav>

    </aside>
  )
}

export default Sidebar;
