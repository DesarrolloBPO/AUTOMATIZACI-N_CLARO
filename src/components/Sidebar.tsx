/** Las pantallas que tiene la aplicación */
export type Page =
  | 'novedades'
  | 'dashboard'
  | 'rpa-excel'
  | 'tipificaciones'
  | 'cortes'
  | 'wasapi'

const pages: { id: Page; label: string; hint: string }[] = [
  { id: 'novedades', label: 'Novedades', hint: 'Archivos que entran' },
  { id: 'dashboard', label: 'Dashboard', hint: 'Envíos y seguimiento' },
  { id: 'rpa-excel', label: 'RPA Excel', hint: 'Dividir y unir bases' },
  { id: 'tipificaciones', label: 'Tipificaciones', hint: 'Interesados y gestión' },
  { id: 'cortes', label: 'Cortes', hint: 'Las tablas del corte' },
  { id: 'wasapi', label: 'Wasapi', hint: 'Chats del día y su dato' },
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
    <aside className="w-64 shrink-0 h-full overflow-y-auto bg-[#0f172a] text-slate-300 flex flex-col border-r border-slate-800/60 shadow-lg">

      {/* Logo */}
      <div className="px-5 pt-6 pb-5 border-b border-slate-800/60">
        <img
          src="/bpo.png"
          alt="Claro BPO"
          className="w-36 h-auto object-contain mx-auto"
        />

        <p className="mt-3 text-center text-[11px] uppercase tracking-widest text-slate-500 font-semibold">
          Monitoreo SharePoint
        </p>
      </div>

      {/* Menú */}
      <nav className="flex-1 p-4 space-y-1.5">
        {pages.map((item) => {
          const active = page === item.id

          return (
            <button
              key={item.id}
              onClick={() => onNavigate(item.id)}
              className={`group w-full flex items-center gap-3 px-3.5 py-3 rounded-xl transition-all duration-200 ease-out ${
                active
                  ? 'bg-blue-600 text-white shadow-md shadow-blue-600/20'
                  : 'text-slate-300 hover:bg-slate-800/60 hover:text-white hover:translate-x-0.5'
              }`}
            >
              {/* Barrita que marca la sección activa, en vez de un icono */}
              <span
                className={`h-8 w-1 rounded-full shrink-0 transition-colors ${
                  active ? 'bg-white' : 'bg-transparent group-hover:bg-slate-600'
                }`}
                aria-hidden="true"
              />

              <span className="min-w-0 text-left">
                <span className="block text-sm font-medium leading-tight">
                  {item.label}
                </span>

                <span
                  className={`block text-[11px] leading-tight truncate transition-colors ${
                    active ? 'text-blue-100' : 'text-slate-500 group-hover:text-slate-400'
                  }`}
                >
                  {item.hint}
                </span>
              </span>
            </button>
          )
        })}
      </nav>

      {/* Pie */}
      <div className="px-5 py-4 border-t border-slate-800/60">
        <p className="text-[11px] text-slate-500 text-center">
          Claro Hogar · Recuperaciones
        </p>
      </div>

    </aside>
  )
}

export default Sidebar
