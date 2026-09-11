import { useMemo, useRef, useState } from 'react'

import { useCortes } from '../hooks/useCortes'
import {
  aFilas,
  asesorDe,
  ASESORES_POR_BLOQUE,
  embudoDe,
  enBloques,
  filaDe,
  hojaDeBloques,
  horaDe,
  pivot,
  porcentaje,
  rotuloHora,
  tituloDeBloque,
} from '../services/cortes'
import type { Gestion, Pivot } from '../services/cortes'
import { llenarPlantilla } from '../services/plantillaCortes'
import type { Directorio } from '../services/plantillaCortes'
import { saveBlob } from '../services/download'

interface CortesProps {
  darkMode: boolean
}

/**
 * Las tres dinámicas de la planilla, con los campos que trae cada una.
 *
 * Salen tal cual del archivo de la operación: la primera vive en la hoja
 * «LLAMADAS POR SKILL» y las otras dos en «Hoja3». Las tres cuentan gestiones
 * con la hora en las columnas; lo que cambia es cómo agrupan las filas.
 */
const TABLAS: {
  titulo: string
  detalle: string
  hoja: string
  /** Se muestra partida de a seis asesores, en vez de toda seguida */
  porBloques?: boolean
  /** Los niveles de fila, de fuera hacia dentro */
  niveles: {
    label: string
    campo: (gestion: Gestion, directorio: Directorio | null) => string
  }[]
}[] = [
  {
    titulo: 'Asesor y embudo',
    detalle: 'Cada asesor con lo que dejó en cada parte del embudo.',
    hoja: 'LLAMADAS POR SKILL',
    porBloques: true,
    niveles: [
      { label: 'Asesor', campo: asesorDe },
      { label: 'Embudo', campo: embudoDe },
    ],
  },
  {
    titulo: 'Tipificación, embudo y asesor',
    detalle: 'Con qué se cerró la gestión, y quién la cerró.',
    hoja: 'Hoja3',
    niveles: [
      { label: 'Tipificación', campo: (gestion) => gestion.resultdesc },
      { label: 'Embudo', campo: embudoDe },
      { label: 'Asesor', campo: asesorDe },
    ],
  },
  {
    titulo: 'Embudo y asesor',
    detalle: 'El embudo del corte, y quién aportó a cada parte.',
    hoja: 'Hoja3',
    niveles: [
      { label: 'Embudo', campo: embudoDe },
      { label: 'Asesor', campo: asesorDe },
    ],
  },
]

/** La hoja del Excel donde caen los bloques de asesores */
const HOJA_BLOQUES = `ASESORES DE A ${ASESORES_POR_BLOQUE}`

interface TablaProps {
  darkMode: boolean
  titulo: string
  detalle: string
  hoja: string
  encabezado: string
  datos: Pivot
  /**
   * Sobre qué total se saca el porcentaje.
   *
   * En una tabla partida en bloques es el del corte entero y no el del bloque:
   * si no, cada bloque sumaría 100 % y no se podrían comparar entre sí.
   */
  base?: number
}

/**
 * Una dinámica en pantalla, con sus niveles sangrados y sus totales.
 *
 * La primera columna y el encabezado quedan fijos al desplazar: es lo que
 * permite leer una tabla de sesenta tipificaciones sin perder de vista de qué
 * fila se trata.
 */
function TablaDinamica({
  darkMode,
  titulo,
  detalle,
  hoja,
  encabezado,
  datos,
  base,
}: TablaProps) {
  const filas = useMemo(() => aFilas(datos.filas), [datos])

  return (
    <section
      className={`rounded-xl border overflow-hidden transition-colors ${
        darkMode ? 'bg-[#111827] border-slate-800' : 'bg-white border-slate-200'
      }`}
    >
      <header
        className={`px-5 py-4 border-b flex flex-wrap items-baseline justify-between gap-2 transition-colors ${
          darkMode ? 'border-slate-800' : 'border-slate-200'
        }`}
      >
        <div>
          <h2
            className={`font-semibold transition-colors ${
              darkMode ? 'text-white' : 'text-slate-900'
            }`}
          >
            {titulo}
          </h2>

          <p
            className={`text-sm transition-colors ${
              darkMode ? 'text-slate-400' : 'text-slate-500'
            }`}
          >
            {detalle}
          </p>
        </div>

        {/* Dónde cae esta misma tabla dentro del Excel */}
        <span
          className={`text-[11px] uppercase tracking-wide px-2 py-1 rounded-md border transition-colors ${
            darkMode
              ? 'border-slate-700 text-slate-400'
              : 'border-slate-200 text-slate-500'
          }`}
        >
          {hoja}
        </span>
      </header>

      {filas.length === 0 ? (
        <p
          className={`px-5 py-8 text-sm text-center transition-colors ${
            darkMode ? 'text-slate-500' : 'text-slate-400'
          }`}
        >
          No hay gestión en este rango.
        </p>
      ) : (
        <div className="overflow-auto max-h-[28rem]">
          <table className="w-full text-sm border-collapse">
            <thead
              className={`sticky top-0 z-10 transition-colors ${
                darkMode ? 'bg-[#0f172a]' : 'bg-slate-50'
              }`}
            >
              <tr>
                <th
                  className={`sticky left-0 z-20 text-left font-semibold px-4 py-2.5 border-b transition-colors ${
                    darkMode
                      ? 'bg-[#0f172a] text-slate-300 border-slate-800'
                      : 'bg-slate-50 text-slate-600 border-slate-200'
                  }`}
                >
                  {encabezado}
                </th>

                {datos.columnas.map((columna) => (
                  <th
                    key={columna}
                    className={`text-right font-semibold px-4 py-2.5 border-b whitespace-nowrap transition-colors ${
                      darkMode
                        ? 'text-slate-300 border-slate-800'
                        : 'text-slate-600 border-slate-200'
                    }`}
                  >
                    {/* La columna es la hora del día, como en la planilla */}
                    {rotuloHora(columna)}
                  </th>
                ))}

                <th
                  className={`text-right font-semibold px-4 py-2.5 border-b whitespace-nowrap transition-colors ${
                    darkMode
                      ? 'text-slate-200 border-slate-800'
                      : 'text-slate-700 border-slate-200'
                  }`}
                >
                  Total
                </th>

                <th
                  className={`text-right font-semibold px-4 py-2.5 border-b whitespace-nowrap transition-colors ${
                    darkMode
                      ? 'text-slate-400 border-slate-800'
                      : 'text-slate-500 border-slate-200'
                  }`}
                >
                  %
                </th>
              </tr>
            </thead>

            <tbody>
              {filas.map((grupo, indice) => (
                <tr
                  key={`${grupo.nivel} ${grupo.valor} ${indice}`}
                  className={
                    darkMode ? 'hover:bg-slate-800/40' : 'hover:bg-slate-50'
                  }
                >
                  <td
                    className={`sticky left-0 px-4 py-2 border-b whitespace-nowrap transition-colors ${
                      grupo.nivel === 0 ? 'font-semibold' : ''
                    } ${
                      darkMode
                        ? 'bg-[#111827] text-slate-200 border-slate-800'
                        : 'bg-white text-slate-700 border-slate-100'
                    }`}
                    // Cada nivel va más adentro, como la dinámica de Excel
                    style={{ paddingLeft: `${1 + grupo.nivel * 1.25}rem` }}
                  >
                    {grupo.valor}
                  </td>

                  {datos.columnas.map((columna) => (
                    <td
                      key={columna}
                      className={`px-4 py-2 text-right tabular-nums border-b transition-colors ${
                        darkMode
                          ? 'text-slate-300 border-slate-800'
                          : 'text-slate-600 border-slate-100'
                      }`}
                    >
                      {grupo.celda(columna) || ''}
                    </td>
                  ))}

                  <td
                    className={`px-4 py-2 text-right tabular-nums font-semibold border-b transition-colors ${
                      darkMode
                        ? 'text-white border-slate-800'
                        : 'text-slate-900 border-slate-100'
                    }`}
                  >
                    {grupo.total}
                  </td>

                  <td
                    className={`px-4 py-2 text-right tabular-nums border-b transition-colors ${
                      darkMode
                        ? 'text-slate-400 border-slate-800'
                        : 'text-slate-500 border-slate-100'
                    }`}
                  >
                    {grupo.nivel === 0
                      ? porcentaje(grupo.total, base ?? datos.total)
                      : ''}
                  </td>
                </tr>
              ))}
            </tbody>

            <tfoot
              className={`sticky bottom-0 transition-colors ${
                darkMode ? 'bg-[#0f172a]' : 'bg-slate-50'
              }`}
            >
              <tr>
                <td
                  className={`sticky left-0 px-4 py-2.5 font-semibold transition-colors ${
                    darkMode
                      ? 'bg-[#0f172a] text-slate-200'
                      : 'bg-slate-50 text-slate-700'
                  }`}
                >
                  {base === undefined ? 'Total general' : 'Total del bloque'}
                </td>

                {datos.columnas.map((columna) => (
                  <td
                    key={columna}
                    className={`px-4 py-2.5 text-right tabular-nums font-semibold transition-colors ${
                      darkMode ? 'text-slate-200' : 'text-slate-700'
                    }`}
                  >
                    {datos.totalColumna(columna)}
                  </td>
                ))}

                <td
                  className={`px-4 py-2.5 text-right tabular-nums font-bold transition-colors ${
                    darkMode ? 'text-white' : 'text-slate-900'
                  }`}
                >
                  {datos.total}
                </td>

                <td />
              </tr>
            </tfoot>
          </table>
        </div>
      )}
    </section>
  )
}

/**
 * Los cortes del día.
 *
 * La operación saca tres cortes diarios y de cada uno arma la misma planilla.
 * Hasta ahora eso salía del panel de OCM a mano —generar el informe de las dos
 * campañas, exportar el CSV, quitar los usuarios que no son asesores, pegarlo
 * en la hoja y refrescar las dinámicas—; aquí se eligen campañas y día, y el
 * Excel sale con todo eso hecho.
 */
function Cortes({ darkMode }: CortesProps) {
  const cortes = useCortes()
  const archivoRef = useRef<HTMLInputElement>(null)

  /**
   * Las tres dinámicas, recalculadas solo al cambiar la gestión o la planilla.
   *
   * La primera sale partida de a seis asesores —`bloques`—; las otras dos van
   * enteras, que es como se leen. Una tabla sin bloques trae un solo bloque,
   * así que la pantalla las pinta todas igual.
   */
  const tablas = useMemo(
    () =>
      TABLAS.map((tabla) => {
        const datos = pivot(cortes.filas, {
          niveles: tabla.niveles.map(
            (nivel) => (gestion: Gestion) => nivel.campo(gestion, cortes.directorio),
          ),
          columna: (gestion) => String(horaDe(gestion)),
        })

        return {
          ...tabla,
          encabezado: tabla.niveles.map((nivel) => nivel.label).join(' › '),
          datos,
          bloques: tabla.porBloques ? enBloques(datos) : [datos],
        }
      }),
    [cortes.filas, cortes.directorio],
  )

  /** Cuántos asesores y cuántas tipificaciones distintas trae el corte */
  const resumen = useMemo(() => {
    const asesores = new Set<string>()
    const tipificaciones = new Set<string>()

    for (const gestion of cortes.filas) {
      asesores.add(gestion.agent)
      tipificaciones.add(gestion.resultdesc)
    }

    return { asesores: asesores.size, tipificaciones: tipificaciones.size }
  }, [cortes.filas])

  const [exportando, setExportando] = useState(false)
  const [exportError, setExportError] = useState<string | null>(null)

  /** Llena la planilla con lo que se está viendo y la baja */
  const exportar = async () => {
    if (!cortes.plantilla) return

    setExportando(true)
    setExportError(null)

    try {
      // Los bloques van al Excel tal como se ven aquí, en su propia hoja
      const porBloques = tablas.find((tabla) => tabla.porBloques)

      const resultado = await llenarPlantilla(
        cortes.plantilla,
        cortes.filas.map((gestion) => filaDe(gestion, cortes.directorio)),
        porBloques
          ? [
              hojaDeBloques(
                HOJA_BLOQUES,
                porBloques.encabezado,
                porBloques.bloques,
                porBloques.datos.total,
              ),
            ]
          : [],
      )

      saveBlob(resultado.blob, `CORTES ${cortes.hasta}.xlsx`)
    } catch (cause) {
      setExportError(
        cause instanceof Error
          ? cause.message
          : 'No se pudo armar el Excel del corte.',
      )
    } finally {
      setExportando(false)
    }
  }

  const cargando = cortes.status === 'loading'

  /** Estilo de los botones que se marcan y desmarcan */
  const chip = (activo: boolean) =>
    `px-3 py-1.5 text-sm font-medium rounded-lg border transition-colors ${
      activo
        ? 'bg-blue-600 text-white border-blue-600'
        : darkMode
          ? 'border-slate-700 text-slate-300 hover:bg-slate-800'
          : 'border-slate-300 text-slate-600 bg-white hover:bg-slate-50'
    }`

  return (
    <div className="space-y-6">

      {/* Título */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1
            className={`text-2xl font-bold transition-colors ${
              darkMode ? 'text-white' : 'text-slate-900'
            }`}
          >
            Cortes
          </h1>

          <p
            className={`mt-1 transition-colors ${
              darkMode ? 'text-slate-400' : 'text-slate-500'
            }`}
          >
            La gestión de OCM puesta en la planilla, con sus tres tablas
            dinámicas.

            {cortes.status === 'ready' &&
              ` ${cortes.filas.length.toLocaleString('es-CO')} gestiones · ` +
                `${resumen.asesores} asesores · ` +
                `${resumen.tipificaciones} tipificaciones.`}

            {cortes.lastSync &&
              ` Leído ${cortes.lastSync.toLocaleTimeString('es-CO')}.`}
          </p>
        </div>

        <div className="shrink-0 flex flex-wrap items-center gap-3">
          <input
            type="date"
            value={cortes.desde}
            max={cortes.hasta}
            onChange={(event) => cortes.setDesde(event.target.value)}
            className="px-3 py-2 text-sm rounded-lg border border-slate-300 text-slate-900 bg-white outline-none focus:ring-2 focus:ring-blue-500"
          />

          <input
            type="date"
            value={cortes.hasta}
            min={cortes.desde}
            onChange={(event) => cortes.setHasta(event.target.value)}
            className="px-3 py-2 text-sm rounded-lg border border-slate-300 text-slate-900 bg-white outline-none focus:ring-2 focus:ring-blue-500"
          />

          <button
            onClick={() => void cortes.refresh(true)}
            disabled={cargando}
            className={`px-4 py-2 text-sm font-medium rounded-lg border transition-colors disabled:opacity-50 disabled:cursor-not-allowed ${
              darkMode
                ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
                : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
            }`}
          >
            {cargando ? 'Leyendo…' : 'Actualizar'}
          </button>

          <button
            onClick={() => void exportar()}
            disabled={
              exportando || cortes.filas.length === 0 || !cortes.plantilla
            }
            className="px-4 py-2 text-sm font-medium rounded-lg bg-blue-600 text-white hover:bg-blue-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
            title={
              cortes.plantilla
                ? 'Llena la planilla y la baja'
                : 'Sin planilla no hay dónde poner los datos'
            }
          >
            {exportando ? 'Armando…' : 'Descargar Excel'}
          </button>
        </div>
      </div>

      {(cortes.error || exportError) && (
        <div className="rounded-xl border border-red-200 dark:border-red-900/60 bg-red-50 dark:bg-red-950/40 px-5 py-4">
          <p className="text-sm text-red-700 dark:text-red-300">{cortes.error ?? exportError}</p>
        </div>
      )}

      {/* Campañas: el corte junta la gestión de las que estén marcadas */}
      <div className="flex flex-wrap items-center gap-2">
        <span
          className={`text-sm transition-colors ${
            darkMode ? 'text-slate-400' : 'text-slate-500'
          }`}
        >
          Campañas:
        </span>

        {cortes.campanas.map((campana) => (
          <button
            key={campana.id}
            onClick={() => cortes.alternarCampana(campana.id)}
            className={chip(cortes.elegidas.includes(campana.id))}
          >
            {campana.name}
          </button>
        ))}
      </div>

      {/* Los usuarios que no son asesores, que por defecto quedan fuera */}
      {cortes.noAsesores.length > 0 && (
        <div
          className={`rounded-xl border px-5 py-4 transition-colors ${
            darkMode
              ? 'bg-[#111827] border-slate-800'
              : 'bg-white border-slate-200'
          }`}
        >
          <p
            className={`text-sm transition-colors ${
              darkMode ? 'text-slate-300' : 'text-slate-600'
            }`}
          >
            Estos usuarios no son asesores —su código no es una cédula— y quedan
            fuera del corte. Marca el que quieras dejar dentro.
          </p>

          <div className="mt-3 flex flex-wrap gap-2">
            {cortes.noAsesores.map((usuario) => (
              <button
                key={usuario.agent}
                onClick={() => cortes.alternarUsuario(usuario.agent)}
                className={chip(cortes.incluidos.includes(usuario.agent))}
              >
                {usuario.agent}

                <span className="ml-2 opacity-70">{usuario.gestiones}</span>
              </button>
            ))}
          </div>
        </div>
      )}

      {/* Las tipificaciones que entran al corte */}
      {cortes.tipificaciones.length > 0 && (
        <div
          className={`rounded-xl border px-5 py-4 transition-colors ${
            darkMode
              ? 'bg-[#111827] border-slate-800'
              : 'bg-white border-slate-200'
          }`}
        >
          <div className="flex flex-wrap items-baseline justify-between gap-3">
            <p
              className={`text-sm transition-colors ${
                darkMode ? 'text-slate-300' : 'text-slate-600'
              }`}
            >
              Tipificaciones del corte. Desmarca la que no quieras ver: sale de
              las tablas y del Excel.

              {cortes.excluidas.length > 0 &&
                ` ${cortes.excluidas.length} fuera.`}
            </p>

            <div className="shrink-0 flex items-center gap-2">
              {/* Lo que puso el marcador —ReCall, Out of Time— no es gestión
                  del asesor, y es lo que más se quita */}
              <button onClick={cortes.soloTipificaciones} className={chip(false)}>
                Quitar estados del marcador
              </button>

              <button
                onClick={cortes.todasLasTipificaciones}
                className={chip(false)}
              >
                Todas
              </button>
            </div>
          </div>

          <div className="mt-3 max-h-56 overflow-y-auto pr-1 grid gap-1 sm:grid-cols-2">
            {cortes.tipificaciones.map((tipificacion) => {
              const dentro = !cortes.excluidas.includes(tipificacion.resultdesc)

              return (
                <label
                  key={tipificacion.resultdesc}
                  className={`flex items-center gap-2 px-2 py-1.5 rounded-lg cursor-pointer transition-colors ${
                    darkMode ? 'hover:bg-slate-800/60' : 'hover:bg-slate-50'
                  } ${dentro ? '' : 'opacity-50'}`}
                >
                  <input
                    type="checkbox"
                    checked={dentro}
                    onChange={() =>
                      cortes.alternarTipificacion(tipificacion.resultdesc)
                    }
                    className="shrink-0"
                  />

                  <span
                    className={`min-w-0 flex-1 text-sm truncate transition-colors ${
                      darkMode ? 'text-slate-300' : 'text-slate-600'
                    }`}
                    title={tipificacion.resultdesc}
                  >
                    {tipificacion.resultdesc}

                    {/* Lo que puso la máquina se distingue a simple vista */}
                    {tipificacion.estadoMarcador && (
                      <span
                        className={`ml-2 text-[11px] uppercase tracking-wide ${
                          darkMode ? 'text-amber-400/80' : 'text-amber-600'
                        }`}
                      >
                        marcador
                      </span>
                    )}
                  </span>

                  <span
                    className={`shrink-0 text-sm tabular-nums transition-colors ${
                      darkMode ? 'text-slate-500' : 'text-slate-400'
                    }`}
                  >
                    {tipificacion.gestiones}
                  </span>
                </label>
              )
            })}
          </div>
        </div>
      )}

      {/* La planilla que se va a llenar */}
      <div
        className={`rounded-xl border px-5 py-4 flex flex-wrap items-center justify-between gap-3 transition-colors ${
          darkMode
            ? 'bg-[#111827] border-slate-800'
            : 'bg-white border-slate-200'
        }`}
      >
        <div>
          <p
            className={`text-sm font-medium transition-colors ${
              darkMode ? 'text-slate-200' : 'text-slate-700'
            }`}
          >
            Planilla: {cortes.plantillaNombre ?? 'ninguna'}
          </p>

          <p
            className={`text-sm transition-colors ${
              darkMode ? 'text-slate-400' : 'text-slate-500'
            }`}
          >
            {cortes.plantillaError ??
              'Los datos van a la hoja «LLAMADAS POR SKILL». Las columnas con ' +
                'fórmula y las tres dinámicas se conservan.'}
          </p>
        </div>

        <div className="shrink-0">
          <input
            ref={archivoRef}
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={(event) => {
              const file = event.target.files?.[0]

              if (file) void cortes.usarPlantilla(file)

              event.target.value = ''
            }}
          />

          <button
            onClick={() => archivoRef.current?.click()}
            className={`px-4 py-2 text-sm font-medium rounded-lg border transition-colors ${
              darkMode
                ? 'border-slate-700 text-slate-200 hover:bg-slate-800'
                : 'border-slate-300 text-slate-700 bg-white hover:bg-slate-50'
            }`}
          >
            Elegir otra…
          </button>
        </div>
      </div>

      {tablas.flatMap((tabla) =>
        tabla.bloques.map((bloque, indice) => (
          <TablaDinamica
            key={`${tabla.titulo} ${indice}`}
            darkMode={darkMode}
            titulo={
              tabla.porBloques
                ? `${tabla.titulo} · ${tituloDeBloque(indice, bloque)}`
                : tabla.titulo
            }
            detalle={
              tabla.porBloques
                ? `${tabla.detalle} Bloque ${indice + 1} de ${tabla.bloques.length}.`
                : tabla.detalle
            }
            hoja={tabla.porBloques ? HOJA_BLOQUES : tabla.hoja}
            encabezado={tabla.encabezado}
            datos={bloque}
            base={tabla.porBloques ? tabla.datos.total : undefined}
          />
        )),
      )}
    </div>
  )
}

export default Cortes
