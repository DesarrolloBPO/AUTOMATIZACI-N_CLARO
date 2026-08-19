import { useMemo, useState } from 'react'

import type { OcmLoadsData } from '../hooks/useOcmLoads'
import type { OcmLoad } from '../services/ocm'

interface OcmLoadPickerProps {
  ocm: OcmLoadsData
  /** Cargas que ya están en la comparación, por idload */
  chosen: ReadonlySet<number>
  onAdd: (loads: OcmLoad[]) => void
  /** Mientras se están trayendo los registros */
  busy: boolean
}

/** dd/mm/aaaa a partir del yyyy-mm-dd que da OCM */
function formatDate(value: string) {
  const [year, month, day] = value.split('-')

  return day ? `${day}/${month}/${year}` : value
}

/**
 * Elige cargas del marcador (OCM) para compararlas.
 *
 * Una carga es una base que ya pasó por el marcador, con la tipificación de
 * cada registro encima. Elegirlas aquí evita el paso de bajarlas del panel de
 * OCM para volverlas a subir: los registros se piden en el momento.
 *
 * Se marcan varias y se traen juntas porque una carga son varias vueltas
 * contra el API; hacerlo de a un clic dejaría la pantalla esperando cada vez.
 */
function OcmLoadPicker({ ocm, chosen, onAdd, busy }: OcmLoadPickerProps) {
  const [search, setSearch] = useState('')
  const [campaign, setCampaign] = useState('Todas')
  const [marked, setMarked] = useState<Set<number>>(new Set())

  const campaigns = useMemo(() => {
    return [...new Set(ocm.loads.map((load) => load.campaign))]
      .filter(Boolean)
      .sort((a, b) => a.localeCompare(b, 'es'))
  }, [ocm.loads])

  const matches = useMemo(() => {
    const needle = search.trim().toLowerCase()

    return ocm.loads.filter((load) => {
      const matchesCampaign =
        campaign === 'Todas' || load.campaign === campaign

      // Se busca por el nombre y por el código: el código es lo que la
      // operación tiene a mano cuando pregunta por una carga puntual
      const matchesSearch =
        !needle ||
        load.name?.toLowerCase().includes(needle) ||
        String(load.code).toLowerCase().includes(needle)

      return matchesCampaign && matchesSearch
    })
  }, [ocm.loads, search, campaign])

  const toggle = (idload: number) => {
    setMarked((previous) => {
      const next = new Set(previous)

      if (next.has(idload)) next.delete(idload)
      else next.add(idload)

      return next
    })
  }

  const add = () => {
    const loads = ocm.loads.filter((load) => marked.has(load.idload))

    setMarked(new Set())
    onAdd(loads)
  }

  return (
    <div className="space-y-3">

      {ocm.error && (
        <p className="text-sm text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
          {ocm.error}
        </p>
      )}

      <div className="flex flex-wrap items-center gap-2">
        <input
          value={search}
          onChange={(event) => setSearch(event.target.value)}
          placeholder="Buscar carga por nombre o código…"
          className="flex-1 min-w-56 border border-slate-300 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
        />

        <select
          value={campaign}
          onChange={(event) => setCampaign(event.target.value)}
          className="border border-slate-300 rounded-lg px-2 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500"
        >
          <option value="Todas">Todas las campañas</option>

          {campaigns.map((item) => (
            <option key={item} value={item}>
              {item}
            </option>
          ))}
        </select>

        <button
          onClick={() => void ocm.refresh(true)}
          disabled={ocm.status === 'loading'}
          className="text-xs font-medium text-slate-500 hover:text-slate-700 disabled:opacity-50"
        >
          {ocm.status === 'loading' ? 'Leyendo…' : 'Actualizar'}
        </button>
      </div>

      <div className="max-h-80 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-100">
        {ocm.status === 'loading' && matches.length === 0 && (
          <p className="px-3 py-6 text-sm text-slate-500 text-center">
            Leyendo las cargas de OCM…
          </p>
        )}

        {ocm.status !== 'loading' && matches.length === 0 && (
          <p className="px-3 py-6 text-sm text-slate-500 text-center">
            {ocm.loads.length === 0
              ? 'OCM no devolvió cargas.'
              : 'Ninguna carga coincide con la búsqueda.'}
          </p>
        )}

        {matches.map((load) => {
          const already = chosen.has(load.idload)
          const isMarked = marked.has(load.idload)

          return (
            <button
              key={load.idload}
              onClick={() => toggle(load.idload)}
              disabled={already || busy}
              className={`w-full flex items-center gap-3 px-3 py-2 text-left transition-colors disabled:opacity-60 ${
                isMarked ? 'bg-blue-50' : 'hover:bg-slate-50'
              }`}
            >
              <span
                className={`w-4 h-4 shrink-0 rounded border flex items-center justify-center text-[10px] text-white ${
                  isMarked || already
                    ? 'bg-blue-700 border-blue-700'
                    : 'border-slate-300'
                }`}
              >
                {(isMarked || already) && '✓'}
              </span>

              <span className="flex-1 min-w-0">
                <span className="block text-sm text-slate-800 truncate">
                  {load.name}
                </span>

                <span className="block text-xs text-slate-500">
                  {formatDate(load.date)} · {load.campaign} · {load.skilldef}
                  {already && ' · ya agregada'}
                </span>
              </span>

              {/* Una carga activa sigue en marcación: su gestión no está cerrada */}
              {load.active === 1 && (
                <span className="shrink-0 text-[10px] font-medium text-amber-700 bg-amber-50 border border-amber-200 rounded px-1.5 py-0.5">
                  en marcación
                </span>
              )}
            </button>
          )
        })}
      </div>

      <div className="flex flex-wrap items-center gap-3">
        <button
          onClick={add}
          disabled={marked.size === 0 || busy}
          className="px-4 py-2 text-sm font-semibold rounded-lg bg-blue-700 text-white hover:bg-blue-800 disabled:opacity-50"
        >
          {busy
            ? 'Trayendo los registros…'
            : marked.size === 1
              ? 'Agregar la carga'
              : marked.size === 0
                ? 'Agregar cargas'
                : `Agregar ${marked.size} cargas`}
        </button>

        <span className="text-xs text-slate-500">
          Los registros se piden a OCM en el momento; una carga grande puede
          tardar unos segundos.
        </span>
      </div>

    </div>
  )
}

export default OcmLoadPicker
