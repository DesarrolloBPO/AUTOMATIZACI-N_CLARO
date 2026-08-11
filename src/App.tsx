import { useMemo, useState, useEffect } from 'react'
import Sidebar from './components/Sidebar'
import Header from './components/Header'
import SendFilters from './components/SendFilters'
import SendTable from './components/SendTable'
import { sends } from './data/sends'
import type { Channel } from './data/sends'

function App() {
  const [date, setDate] = useState('')
  const [channel, setChannel] = useState<Channel | 'Todos'>('Todos')
  const [group, setGroup] = useState('Todos')
  const [minQuantity, setMinQuantity] = useState('')
  const [maxQuantity, setMaxQuantity] = useState('')

  // 1. Estado para el modo oscuro/claro
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    const savedTheme = localStorage.getItem('theme')
    return savedTheme ? savedTheme === 'dark' : true
  })

  // 2. Efecto para alternar la clase "dark" en el <html> y guardar la preferencia
  useEffect(() => {
    const root = document.documentElement
    if (darkMode) {
      root.classList.add('dark')
      localStorage.setItem('theme', 'dark')
    } else {
      root.classList.remove('dark')
      localStorage.setItem('theme', 'light')
    }
  }, [darkMode])

  // 3. Función que se ejecutará al hacer clic en el botón del Header
  const toggleDarkMode = () => {
    setDarkMode((prev) => !prev)
  }

  const groups = useMemo(() => {
    return [...new Set(sends.map((send) => send.group))]
  }, [])

  const filteredSends = useMemo(() => {
    return sends.filter((send) => {
      const matchesDate = !date || send.date === date
      const matchesChannel = channel === 'Todos' || send.channel === channel
      const matchesGroup = group === 'Todos' || send.group === group
      const matchesMinQuantity =
        !minQuantity || send.quantity >= Number(minQuantity)
      const matchesMaxQuantity =
        !maxQuantity || send.quantity <= Number(maxQuantity)

      return (
        matchesDate &&
        matchesChannel &&
        matchesGroup &&
        matchesMinQuantity &&
        matchesMaxQuantity
      )
    })
  }, [date, channel, group, minQuantity, maxQuantity])

  // Cálculo corregido para SMS
  const totalSMS = useMemo(() => {
    return filteredSends
      .filter((send) => send.channel === 'SMS')
      .reduce((total, send) => total + send.quantity, 0)
  }, [filteredSends])

  // Cálculo para WhatsApp
  const totalWhatsApp = useMemo(() => {
    return filteredSends
      .filter((send) => send.channel === 'WhatsApp')
      .reduce((total, send) => total + send.quantity, 0)
  }, [filteredSends])

  return (
    <div
      className={`min-h-screen flex transition-colors duration-300 ${
        darkMode ? 'bg-[#0b0f19] text-white' : 'bg-slate-100 text-slate-800'
      }`}
    >
      <Sidebar />

      <div className="flex-1 flex flex-col min-w-0">
        {/* Conectamos las props con el Header */}
        <Header darkMode={darkMode} toggleDarkMode={toggleDarkMode} />

        <main className="p-8 flex-1">
          <div className="mb-8">
            <h1
              className={`text-2xl font-bold transition-colors ${
                darkMode ? 'text-white' : 'text-slate-900'
              }`}
            >
              Control de Envíos de Mensajes
            </h1>

            <p
              className={`mt-1 transition-colors ${
                darkMode ? 'text-slate-400' : 'text-slate-500'
              }`}
            >
              Consulta y filtra los envíos realizados.
            </p>
          </div>

          {/* Tarjetas KPI con animación de cambio de tema */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-5 mb-8">
            {/* Tarjeta 1: Total Envíos */}
            <div
              className={`rounded-xl p-5 shadow-md flex flex-col justify-between transition-colors ${
                darkMode
                  ? 'bg-blue-800 text-white border border-blue-700 shadow-blue-900/30'
                  : 'bg-blue-700 text-white border border-blue-600 shadow-blue-700/20'
              }`}
            >
              <p className="text-sm font-medium text-blue-100">
                Envíos Encontrados
              </p>
              <p className="text-3xl font-bold mt-2">
                {filteredSends.length}
              </p>
            </div>

            {/* Tarjeta 2: Mensajes SMS */}
            <div
              className={`rounded-xl p-5 shadow-md flex flex-col justify-between transition-colors ${
                darkMode
                  ? 'bg-blue-800 text-white border border-blue-700 shadow-blue-900/30'
                  : 'bg-blue-700 text-white border border-blue-600 shadow-blue-700/20'
              }`}
            >
              <p className="text-sm font-medium text-blue-100">
                Mensajes SMS
              </p>
              <p className="text-3xl font-bold mt-2">
                {totalSMS.toLocaleString('es-CO')}
              </p>
            </div>

            {/* Tarjeta 3: WhatsApp */}
            <div
              className={`rounded-xl p-5 shadow-md flex flex-col justify-between transition-colors ${
                darkMode
                  ? 'bg-blue-800 text-white border border-blue-700 shadow-blue-900/30'
                  : 'bg-blue-700 text-white border border-blue-600 shadow-blue-700/20'
              }`}
            >
              <p className="text-sm font-medium text-blue-100">
                WhatsApp
              </p>
              <p className="text-3xl font-bold mt-2">
                {totalWhatsApp.toLocaleString('es-CO')}
              </p>
            </div>
          </div>

          <div className="space-y-6">
            <SendFilters
              date={date}
              channel={channel}
              group={group}
              minQuantity={minQuantity}
              maxQuantity={maxQuantity}
              groups={groups}
              onDateChange={setDate}
              onChannelChange={setChannel}
              onGroupChange={setGroup}
              onMinQuantityChange={setMinQuantity}
              onMaxQuantityChange={setMaxQuantity}
            />

            <SendTable sends={filteredSends} />
          </div>
        </main>
      </div>
    </div>
  )
}

export default App