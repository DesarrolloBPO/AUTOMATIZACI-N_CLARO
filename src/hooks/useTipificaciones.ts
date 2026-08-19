import { useCallback, useEffect, useMemo, useRef, useState } from 'react'

import {
  CATALOG_URL,
  CHANNELS,
  parseCatalog,
  scoreColumns,
} from '../services/tipificaciones'
import type {
  CatalogEntry,
  ChannelRules,
  ColumnMatch,
} from '../services/tipificaciones'
import { fetchOcmRecords } from '../services/ocm'
import type { OcmLoad } from '../services/ocm'
import { buildReport } from '../services/tipificacionesReport'
import type { Report } from '../services/tipificacionesReport'
import { parseWorkbook } from '../services/workbook'
import type { SheetData } from '../services/workbook'

/** De dónde salió lo que se está comparando */
export type FileOrigin = 'local' | 'ocm'

/** Un archivo cargado */
export interface LoadedFile {
  /** Clave única en la lista */
  key: string
  name: string
  origin: FileOrigin
  data: SheetData
  /** Por qué no se pudo leer, si fue el caso */
  error: string | null
  /**
   * Campaña de la carga en OCM: es lo que dice si la base es de Out o de
   * Recuperaciones, y con eso se propone el nombre del documento. Los archivos
   * arrastrados desde el equipo no la traen: ahí solo queda el nombre.
   */
  campaign?: string | null
  /** Fecha de la carga en OCM (yyyy-mm-dd) */
  date?: string | null
}

export interface TipificacionesData {
  catalog: CatalogEntry[]
  catalogError: string | null
  loadingCatalog: boolean
  files: LoadedFile[]
  /** Los que sí se pudieron leer */
  readable: LoadedFile[]
  /** Si hay algún archivo leyéndose */
  busy: boolean
  /**
   * Todo lo calculado sobre los archivos ya juntados. null mientras no haya
   * ninguno legible o no haya cargado el catálogo.
   */
  report: Report | null
  /** Puntaje de cada columna del conjunto, para los desplegables */
  columns: ColumnMatch[]
  add: (files: FileList | File[]) => Promise<void>
  /** Trae los registros de unas cargas de OCM y las suma a la comparación */
  addFromOcm: (loads: OcmLoad[]) => Promise<void>
  /** Cargas de OCM que ya están en la lista, por su idload */
  ocmChosen: ReadonlySet<number>
  remove: (key: string) => void
  clear: () => void
  /** Cambia a mano la columna de tipificaciones; null vuelve a la detección */
  setTipColumn: (column: number | null) => void
  /** Cambia a mano la columna que se cuenta en el resumen */
  setValueColumn: (column: number | null) => void
  /** Si esas columnas las eligió el usuario o la detección */
  manual: { tipificacion: boolean; value: boolean }
  /** Las reglas del canal con el que se está trabajando */
  rules: ChannelRules
  setChannel: (id: ChannelRules['id']) => void
  /** Ajustes sobre las reglas del canal, por si un reporte viene distinto */
  setOnlyUppercase: (value: boolean) => void
  setAgentValue: (value: string | null) => void
}

/**
 * Los Excel que se van a comparar y el catálogo contra el que se comparan.
 *
 * Los archivos se leen en el navegador, igual que en RPA Excel: nada sube a
 * ningún lado. Y se tratan como uno solo: dos lotes de la misma base son un
 * único conjunto de registros, que es como se gestionan en la operación.
 */
export function useTipificaciones(): TipificacionesData {
  const [catalog, setCatalog] = useState<CatalogEntry[]>([])
  const [catalogError, setCatalogError] = useState<string | null>(null)
  const [loadingCatalog, setLoadingCatalog] = useState(true)
  const [files, setFiles] = useState<LoadedFile[]>([])
  const [busy, setBusy] = useState(false)

  /** null mientras la columna la elija la detección */
  const [tipChoice, setTipChoice] = useState<number | null>(null)
  const [valueChoice, setValueChoice] = useState<number | null>(null)

  /** El canal decide de qué columna se lee y con qué filtro */
  const [rules, setRules] = useState<ChannelRules>(CHANNELS[0])

  /** Para no rehacer el trabajo cuando solo cambia una elección */
  const catalogRef = useRef<CatalogEntry[]>([])

  useEffect(() => {
    let cancelled = false

    const load = async () => {
      try {
        const response = await fetch(CATALOG_URL)

        if (!response.ok) {
          throw new Error(`el archivo respondió ${response.status}.`)
        }

        const entries = parseCatalog(
          await parseWorkbook(await response.arrayBuffer()),
        )

        if (cancelled) return

        catalogRef.current = entries
        setCatalog(entries)
      } catch (cause) {
        if (cancelled) return

        setCatalogError(
          cause instanceof Error
            ? `No se pudo leer el catálogo de tipificaciones: ${cause.message}`
            : 'No se pudo leer el catálogo de tipificaciones.',
        )
      } finally {
        if (!cancelled) setLoadingCatalog(false)
      }
    }

    void load()

    return () => {
      cancelled = true
    }
  }, [])

  const add = useCallback(async (incoming: FileList | File[]) => {
    const list = [...incoming]

    if (list.length === 0) return

    setBusy(true)

    try {
      const loaded: LoadedFile[] = []

      for (const file of list) {
        // La clave lleva tamaño y fecha: dos archivos distintos con el mismo
        // nombre no se pisan en la lista
        const key = `${file.name}:${file.size}:${file.lastModified}`

        try {
          loaded.push({
            key,
            name: file.name,
            origin: 'local',
            data: await parseWorkbook(await file.arrayBuffer()),
            error: null,
          })
        } catch (cause) {
          loaded.push({
            key,
            name: file.name,
            origin: 'local',
            data: { sheetName: '', headers: [], rows: [] },
            error:
              cause instanceof Error
                ? cause.message
                : 'No se pudo leer el archivo.',
          })
        }
      }

      setFiles((previous) => [
        ...previous,
        ...loaded.filter(
          (file) => !previous.some((known) => known.key === file.key),
        ),
      ])
    } finally {
      setBusy(false)
    }
  }, [])

  /** La clave de una carga: es lo que evita traerla dos veces */
  const ocmKey = (load: OcmLoad) => `ocm:${load.idload}`

  /**
   * Trae los registros de unas cargas de OCM.
   *
   * Una carga grande son varias vueltas contra el API, así que se piden de a
   * una y no todas a la vez. Cada una entra a la lista como un archivo más: de
   * ahí en adelante se juntan igual que los lotes de una misma base.
   */
  const addFromOcm = useCallback(async (loads: OcmLoad[]) => {
    if (loads.length === 0) return

    setBusy(true)

    try {
      const loaded: LoadedFile[] = []

      for (const load of loads) {
        const key = ocmKey(load)

        try {
          loaded.push({
            key,
            name: load.name,
            origin: 'ocm',
            data: await fetchOcmRecords(load),
            error: null,
            campaign: load.campaign,
            date: load.date,
          })
        } catch (cause) {
          loaded.push({
            key,
            name: load.name,
            origin: 'ocm',
            data: { sheetName: '', headers: [], rows: [] },
            campaign: load.campaign,
            date: load.date,
            error:
              cause instanceof Error
                ? cause.message
                : 'No se pudieron leer los registros de la carga.',
          })
        }
      }

      setFiles((previous) => [
        ...previous,
        ...loaded.filter(
          (file) => !previous.some((known) => known.key === file.key),
        ),
      ])
    } finally {
      setBusy(false)
    }
  }, [])

  /** Al cambiar los archivos las columnas se vuelven a detectar */
  const resetChoices = useCallback(() => {
    setTipChoice(null)
    setValueChoice(null)
  }, [])

  const remove = useCallback(
    (key: string) => {
      setFiles((previous) => previous.filter((file) => file.key !== key))
      resetChoices()
    },
    [resetChoices],
  )

  const clear = useCallback(() => {
    setFiles([])
    resetChoices()
  }, [resetChoices])

  const readable = useMemo(
    () => files.filter((file) => !file.error),
    [files],
  )

  /** Para que la lista de OCM marque las cargas que ya están elegidas */
  const ocmChosen = useMemo(() => {
    return new Set(
      files
        .filter((file) => file.origin === 'ocm')
        .map((file) => Number(file.key.slice('ocm:'.length))),
    )
  }, [files])

  const report = useMemo(() => {
    if (readable.length === 0 || catalog.length === 0) return null

    try {
      return buildReport(
        readable.map((file) => file.data),
        catalog,
        rules,
        { tipificacion: tipChoice, value: valueChoice },
      )
    } catch {
      return null
    }
  }, [readable, catalog, rules, tipChoice, valueChoice])

  /** Cambiar de canal vuelve a las reglas de fábrica y a detectar columnas */
  const setChannel = useCallback(
    (id: ChannelRules['id']) => {
      const channel = CHANNELS.find((item) => item.id === id)

      if (!channel) return

      setRules(channel)
      resetChoices()
    },
    [resetChoices],
  )

  const setOnlyUppercase = useCallback((value: boolean) => {
    setRules((previous) => ({ ...previous, onlyUppercase: value }))
  }, [])

  const setAgentValue = useCallback((value: string | null) => {
    setRules((previous) => ({ ...previous, agentValue: value }))
  }, [])

  const columns = useMemo(() => {
    return report ? scoreColumns(report.sheet, catalog) : []
  }, [report, catalog])

  return {
    catalog,
    catalogError,
    loadingCatalog,
    files,
    readable,
    busy,
    report,
    columns,
    add,
    addFromOcm,
    ocmChosen,
    remove,
    clear,
    setTipColumn: setTipChoice,
    setValueColumn: setValueChoice,
    manual: { tipificacion: tipChoice !== null, value: valueChoice !== null },
    rules,
    setChannel,
    setOnlyUppercase,
    setAgentValue,
  }
}
