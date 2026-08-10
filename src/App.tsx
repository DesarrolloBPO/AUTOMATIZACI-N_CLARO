import Sidebar from './components/Sidebar'
import Header from './components/Header'
import StatCard from './components/StatCard'
import ActivityTable from './components/ActivityTable'

function App() {
  return (
    <div className="min-h-screen bg-slate-100 flex">
      <Sidebar />

      <div className="flex-1">
        <Header />

        <main className="p-8">
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-5 mb-8">
            <StatCard
              title="Documentos enviados"
              value="248"
              description="+12% respecto a ayer"
            />

            <StatCard
              title="Pendientes"
              value="12"
              description="Requieren atención"
            />

            <StatCard
              title="Errores"
              value="3"
              description="Durante las últimas 24 horas"
            />

            <StatCard
              title="Enviados hoy"
              value="67"
              description="Desde las 00:00"
            />
          </div>

          <ActivityTable />
        </main>
      </div>
    </div>
  )
}

export default App
