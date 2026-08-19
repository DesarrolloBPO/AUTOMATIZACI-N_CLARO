import { useCallback, useEffect, useState } from 'react'

import { DEFAULT_TEMPLATE_URL, toTemplate } from '../services/rpaExcel'
import type { RpaTemplate } from '../services/rpaExcel'
import { parseWorkbook } from '../services/workbook'

export interface RpaTemplateData {
  /** null cuando se trabaja sin plantilla, con el encabezado del propio archivo */
  template: RpaTemplate | null
  loading: boolean
  error: string | null
  /** Vuelve a la plantilla que trae la aplicación */
  loadDefault: () => Promise<void>
  /** Toma otro Excel como plantilla; solo se lee su fila de encabezados */
  loadFile: (file: File) => Promise<void>
  /** Deja de usar plantilla: los archivos salen con sus propias columnas */
  clear: () => void
}

/** Nombre con el que se muestra la plantilla de la aplicación */
const DEFAULT_NAME = 'ejemploExcel.xlsx (la de RPA Excel)'

/**
 * La plantilla con la que salen los archivos divididos y unidos.
 *
 * Arranca con la que viene en public/plantilla, que es la misma de la app de
 * escritorio. Cambiarla es cambiar las columnas del resultado, así que se puede
 * poner otra o quitarla del todo.
 */
export function useRpaTemplate(): RpaTemplateData {
  const [template, setTemplate] = useState<RpaTemplate | null>(null)
  const [loading, setLoading] = useState(true)
  const [error, setError] = useState<string | null>(null)

  const load = useCallback(
    async (name: string, read: () => Promise<ArrayBuffer>) => {
      setLoading(true)
      setError(null)

      try {
        const buffer = await read()

        // Los bytes se conservan en la plantilla: con ellos el resultado sale
        // con el formato de la plantilla (las rayas de la Tabla), no desde cero
        setTemplate(toTemplate(name, await parseWorkbook(buffer), buffer))
      } catch (cause) {
        setError(
          cause instanceof Error
            ? `No se pudo leer la plantilla: ${cause.message}`
            : 'No se pudo leer la plantilla.',
        )
        setTemplate(null)
      } finally {
        setLoading(false)
      }
    },
    [],
  )

  const loadDefault = useCallback(async () => {
    await load(DEFAULT_NAME, async () => {
      const response = await fetch(DEFAULT_TEMPLATE_URL)

      if (!response.ok) {
        throw new Error(`el archivo respondió ${response.status}.`)
      }

      return response.arrayBuffer()
    })
  }, [load])

  const loadFile = useCallback(
    async (file: File) => {
      await load(file.name, () => file.arrayBuffer())
    },
    [load],
  )

  const clear = useCallback(() => {
    setTemplate(null)
    setError(null)
    setLoading(false)
  }, [])

  useEffect(() => {
    void loadDefault()
  }, [loadDefault])

  return { template, loading, error, loadDefault, loadFile, clear }
}
