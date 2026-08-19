import { useCallback, useRef, useState } from 'react'

import {
  countRows,
  parseWorkbook,
  readPhonesOf,
  splitIntoParts,
  toCsvBlob,
  toXlsxBlob,
} from '../services/workbook'
import { safeFileName, saveBlob, stripExtension } from '../services/download'
import type { SendRecord } from '../data/sends'

export type ExportFormat = 'xlsx' | 'csv'

/** Cómo terminó la subida de los lotes a SharePoint */
export interface UploadResult {
  /** Cuántos quedaron arriba */
  subidos: number
  /** Cuántos se intentaron */
  total: number
  /** Nombre y motivo de los que no se pudieron subir */
  fallidos: { name: string; motivo: string }[]
}

export interface FileActions {
  /** Id del envío que está descargando o procesando, para deshabilitar botones */
  busyId: string | null
  error: string | null
  clearError: () => void
  /** Resultado de la última subida de lotes, para avisarlo en pantalla */
  upload: UploadResult | null
  clearUpload: () => void
  countRowsOf: (send: SendRecord) => Promise<number | null>
  /** Los celulares de la base, para saber qué envío de la plataforma fue */
  phonesOf: (send: SendRecord) => Promise<string[] | null>
  downloadOriginal: (send: SendRecord) => Promise<void>
  downloadAs: (send: SendRecord, format: ExportFormat) => Promise<void>
  downloadBatches: (
    send: SendRecord,
    parts: number,
    format: ExportFormat,
  ) => Promise<void>
}

/**
 * Acciones sobre los archivos de SharePoint: descargar, convertir a CSV y
 * dividir en lotes. El contenido descargado se guarda en memoria para no
 * volver a bajarlo en cada acción sobre el mismo archivo.
 */
export function useFileActions(
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>,
  uploadSibling: (itemId: string, name: string, blob: Blob) => Promise<unknown>,
  onUploaded?: () => void,
): FileActions {
  const [busyId, setBusyId] = useState<string | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [upload, setUpload] = useState<UploadResult | null>(null)

  const cache = useRef(new Map<string, ArrayBuffer>())

  const getBuffer = useCallback(
    async (send: SendRecord) => {
      const cached = cache.current.get(send.id)

      if (cached) return cached

      const buffer = await fetchFileBuffer(send.id)
      cache.current.set(send.id, buffer)

      return buffer
    },
    [fetchFileBuffer],
  )

  /** Envuelve una acción con el estado de ocupado y el manejo de errores */
  const run = useCallback(
    async <T,>(send: SendRecord, action: () => Promise<T>) => {
      setBusyId(send.id)
      setError(null)

      try {
        return await action()
      } catch (cause) {
        setError(
          cause instanceof Error
            ? `${send.fileName ?? 'Archivo'}: ${cause.message}`
            : 'No se pudo procesar el archivo.',
        )

        return null
      } finally {
        setBusyId(null)
      }
    },
    [],
  )

  const countRowsOf = useCallback(
    async (send: SendRecord) => {
      if (!send.fileName) return null

      return run(send, async () => countRows(await getBuffer(send)))
    },
    [getBuffer, run],
  )

  const phonesOf = useCallback(
    async (send: SendRecord) => {
      if (!send.fileName) return null

      return run(send, async () => readPhonesOf(await getBuffer(send)))
    },
    [getBuffer, run],
  )

  const downloadAs = useCallback(
    async (send: SendRecord, format: ExportFormat) => {
      await run(send, async () => {
        const data = await parseWorkbook(await getBuffer(send))
        const base = safeFileName(stripExtension(send.fileName ?? 'archivo'))

        const blob =
          format === 'csv'
            ? await toCsvBlob(data, data.rows)
            : await toXlsxBlob(data, data.rows)

        saveBlob(blob, `${base}.${format}`)
      })
    },
    [getBuffer, run],
  )

  const downloadOriginal = useCallback(
    async (send: SendRecord) => {
      await run(send, async () => {
        const buffer = await getBuffer(send)

        saveBlob(
          new Blob([buffer]),
          safeFileName(send.fileName ?? 'archivo'),
        )
      })
    },
    [getBuffer, run],
  )

  /**
   * Divide el archivo en lotes, los baja en un zip y los sube a SharePoint,
   * a la misma carpeta del día donde vive la base original.
   *
   * Se suben uno por uno y no todos a la vez: Graph rechaza las peticiones
   * seguidas. Si alguno falla, los demás siguen y al final se dice cuáles no
   * quedaron, en vez de perder la división entera por uno.
   */
  const downloadBatches = useCallback(
    async (send: SendRecord, parts: number, format: ExportFormat) => {
      setUpload(null)

      await run(send, async () => {
        const data = await parseWorkbook(await getBuffer(send))
        const chunks = splitIntoParts(data.rows, parts)
        const base = safeFileName(stripExtension(send.fileName ?? 'archivo'))

        // JSZip solo hace falta aquí, así que se carga en este momento
        const { default: JSZip } = await import('jszip')

        // Los lotes van en un zip: bajar varios archivos sueltos hace que el
        // navegador pida permiso para descargas múltiples
        const zip = new JSZip()

        const lotes: { name: string; blob: Blob }[] = []

        for (const [index, rows] of chunks.entries()) {
          // Los lotes se nombran como en SharePoint: la base y «Lote N» detrás
          const name = `${base} Lote${index + 1}.${format}`

          const blob =
            format === 'csv'
              ? await toCsvBlob(data, rows)
              : await toXlsxBlob(data, rows)

          zip.file(name, blob)
          lotes.push({ name, blob })
        }

        const archive = await zip.generateAsync({ type: 'blob' })

        saveBlob(archive, `${base} - ${chunks.length} lotes.zip`)

        // Sin archivo en SharePoint no hay carpeta donde dejarlos
        if (!send.fileName) return

        const fallidos: UploadResult['fallidos'] = []

        for (const lote of lotes) {
          try {
            await uploadSibling(send.id, lote.name, lote.blob)
          } catch (cause) {
            fallidos.push({
              name: lote.name,
              motivo:
                cause instanceof Error ? cause.message : 'Error inesperado.',
            })
          }
        }

        setUpload({
          subidos: lotes.length - fallidos.length,
          total: lotes.length,
          fallidos,
        })

        // Que la tabla muestre los lotes recién subidos
        if (fallidos.length < lotes.length) onUploaded?.()
      })
    },
    [getBuffer, onUploaded, run, uploadSibling],
  )

  const clearError = useCallback(() => setError(null), [])
  const clearUpload = useCallback(() => setUpload(null), [])

  return {
    busyId,
    error,
    clearError,
    upload,
    clearUpload,
    countRowsOf,
    phonesOf,
    downloadOriginal,
    downloadAs,
    downloadBatches,
  }
}
