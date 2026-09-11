import { useCallback, useRef, useState } from 'react'

import {
  applyTemplate,
  calcularTamanos,
  fillFirstColumn,
  findRpaColumn,
  markRpaColumn,
  mergedBaseName,
  splitBySizes,
} from '../services/rpaExcel'
import type { RpaTemplate, SplitMode } from '../services/rpaExcel'
import { buildRpaXlsx } from '../services/rpaStyledXlsx'
import { deliverToRpa, fetchBuzonBuffer, rpaFor } from '../services/buzon'
import type { BuzonStage } from '../services/buzon'
import {
  mergeSheets,
  parseWorkbook,
  toCsvBlob,
  toXlsxBlob,
} from '../services/workbook'
import type { SheetData } from '../services/workbook'
import { safeFileName, saveBlob, stripExtension } from '../services/download'
import type { ExportFormat } from './useFileActions'

/**
 * Un archivo elegido para dividir o unir. Puede venir de tres lados: de la
 * carpeta Base Plana de SharePoint, del equipo, o del buzón de los robots
 * —normalmente de `salida`, que es lo que hay que volver a unir—.
 */
export interface RpaSource {
  /** Clave única dentro de la lista */
  key: string
  name: string
  /** Id en SharePoint; null cuando el archivo no viene de allá */
  itemId: string | null
  size: number | null
  /** Archivo del equipo, cuando fue el usuario quien lo eligió */
  file?: File
  /** De qué robot y de qué carpeta salió, cuando viene del buzón */
  buzon?: { rpa: string; stage: BuzonStage }
}

/** Cómo terminó una división o una unión */
export interface RpaResult {
  /** Qué archivos se generaron, en orden */
  generados: { name: string; rows: number }[]
  /** Cuántos quedaron en SharePoint (0 si no se pidió subirlos) */
  subidos: number
  /** Nombre y motivo de los que no se pudieron subir */
  fallidos: { name: string; motivo: string }[]
  /** Si se intentó subirlos a SharePoint */
  intentoSubida: boolean
  /** Cómo fue el reparto al buzón de los robots */
  buzon: {
    /** Si se pidió repartir */
    intento: boolean
    /** Qué parte quedó en la entrada de qué robot */
    entregados: { name: string; rpa: string }[]
    /** Las que no se pudieron dejar, con el motivo */
    fallidos: { name: string; rpa: string; motivo: string }[]
  }
}

/** Nada repartido: lo que lleva un resultado cuando el buzón no se tocó */
const SIN_BUZON: RpaResult['buzon'] = {
  intento: false,
  entregados: [],
  fallidos: [],
}

export interface SplitOptions {
  mode: SplitMode
  value: number | number[]
  format: ExportFormat
  /** Dejar también las partes junto al archivo original en SharePoint */
  upload: boolean
  /** Columnas con las que salen las partes; null para usar las del archivo */
  template: RpaTemplate | null
  /** Dejar cada parte en la entrada de su robot: RPA1 a RPA1, RPA2 a RPA2… */
  buzon: boolean
  /** Bajar además el .zip con las partes */
  download: boolean
}

export interface MergeOptions {
  format: ExportFormat
  upload: boolean
  template: RpaTemplate | null
}

export interface RpaExcel {
  busy: boolean
  /** Avance de 0 a 100, o null cuando no hay nada corriendo */
  progress: number | null
  /** Detalle del proceso, como el recuadro negro de la app de escritorio */
  log: string[]
  error: string | null
  result: RpaResult | null
  reset: () => void
  /** Cuántos registros tiene un archivo, para mostrarlo antes de dividir */
  countRows: (source: RpaSource) => Promise<number>
  split: (source: RpaSource, options: SplitOptions) => Promise<void>
  merge: (sources: RpaSource[], options: MergeOptions) => Promise<void>
}

/**
 * Serializa las filas al formato pedido.
 *
 * En xlsx, si hay plantilla se escribe partiendo de sus bytes para conservar su
 * formato —las rayas de la Tabla, los anchos—; el encabezado sale de la propia
 * plantilla, así que aquí solo van las filas de datos. Si por lo que sea el
 * escritor con estilos falla, se cae al de SheetJS: mejor un archivo sin rayas
 * que ningún archivo. En CSV no hay estilos que conservar.
 */
async function toBlob(
  data: SheetData,
  rows: unknown[][],
  format: ExportFormat,
  template: RpaTemplate | null,
) {
  if (format === 'csv') return toCsvBlob(data, rows)

  if (template?.buffer) {
    try {
      return await buildRpaXlsx(template.buffer, rows)
    } catch {
      // Se cae a SheetJS: sale sin el formato de la plantilla, pero sale
    }
  }

  return toXlsxBlob(data, rows)
}

/**
 * Dividir y unir bases, como la app de escritorio RPAExcel pero dentro del
 * navegador: SheetJS lee y escribe los archivos, y JSZip los baja juntos.
 *
 * Lo que se genera siempre se descarga. Subirlo a SharePoint es opcional y
 * solo aplica a los archivos que salieron de allá: es la única forma de saber
 * en qué carpeta van.
 */
export function useRpaExcel(
  fetchFileBuffer: (itemId: string) => Promise<ArrayBuffer>,
  uploadSibling: (itemId: string, name: string, blob: Blob) => Promise<unknown>,
  onUploaded?: () => void,
  onDelivered?: () => void,
): RpaExcel {
  const [busy, setBusy] = useState(false)
  const [progress, setProgress] = useState<number | null>(null)
  const [log, setLog] = useState<string[]>([])
  const [error, setError] = useState<string | null>(null)
  const [result, setResult] = useState<RpaResult | null>(null)

  /** El contenido leído se guarda para no volver a bajarlo en cada intento */
  const cache = useRef(new Map<string, ArrayBuffer>())

  const readSource = useCallback(
    async (source: RpaSource) => {
      const cached = cache.current.get(source.key)

      if (cached) return cached

      const buffer = source.file
        ? await source.file.arrayBuffer()
        : source.buzon
          ? await fetchBuzonBuffer(
              source.buzon.rpa,
              source.buzon.stage,
              source.name,
            )
          : await fetchFileBuffer(source.itemId as string)

      cache.current.set(source.key, buffer)

      return buffer
    },
    [fetchFileBuffer],
  )

  const append = useCallback((line: string) => {
    setLog((previous) => [...previous, line])
  }, [])

  const reset = useCallback(() => {
    setLog([])
    setError(null)
    setResult(null)
    setProgress(null)
  }, [])

  const countRows = useCallback(
    async (source: RpaSource) => {
      return (await parseWorkbook(await readSource(source))).rows.length
    },
    [readSource],
  )

  /** Envuelve el proceso con el estado de ocupado y el manejo de errores */
  const run = useCallback(
    async (action: () => Promise<RpaResult>) => {
      setBusy(true)
      setError(null)
      setResult(null)
      setLog([])
      setProgress(0)

      try {
        setResult(await action())
        setProgress(100)
      } catch (cause) {
        setError(
          cause instanceof Error
            ? cause.message
            : 'No se pudo procesar el archivo.',
        )
        setProgress(null)
      } finally {
        setBusy(false)
      }
    },
    [],
  )

  /**
   * Sube los archivos generados a la carpeta del original, uno por uno.
   *
   * Graph rechaza las peticiones seguidas, así que no van todas a la vez. Si
   * alguna falla las demás siguen, y al final se dice cuáles no quedaron.
   */
  const uploadAll = useCallback(
    async (itemId: string, files: { name: string; blob: Blob }[]) => {
      const fallidos: RpaResult['fallidos'] = []

      for (const file of files) {
        try {
          await uploadSibling(itemId, file.name, file.blob)
          append(`SUBIDO a SharePoint: ${file.name}`)
        } catch (cause) {
          const motivo =
            cause instanceof Error ? cause.message : 'Error inesperado.'

          fallidos.push({ name: file.name, motivo })
          append(`NO SUBIDO: ${file.name} — ${motivo}`)
        }
      }

      if (fallidos.length < files.length) onUploaded?.()

      return fallidos
    },
    [append, onUploaded, uploadSibling],
  )

  /**
   * Deja cada parte en la entrada del robot al que le toca.
   *
   * Va parte por parte y sigue aunque una falle: si RPA2 ya tenía un archivo
   * con ese nombre, no hay por qué dejar a RPA1 sin el suyo. Lo que no quedó
   * se dice al final, con el motivo.
   */
  const deliverAll = useCallback(
    async (files: { name: string; blob: Blob; rpa: string }[]) => {
      const entregados: RpaResult['buzon']['entregados'] = []
      const fallidos: RpaResult['buzon']['fallidos'] = []

      for (const file of files) {
        try {
          await deliverToRpa(file.rpa, file.name, file.blob)

          entregados.push({ name: file.name, rpa: file.rpa })
          append(`ENTREGADO a ${file.rpa}/entrada: ${file.name}`)
        } catch (cause) {
          const motivo =
            cause instanceof Error ? cause.message : 'Error inesperado.'

          fallidos.push({ name: file.name, rpa: file.rpa, motivo })
          append(`NO ENTREGADO a ${file.rpa}: ${file.name} — ${motivo}`)
        }
      }

      if (entregados.length) onDelivered?.()

      return { intento: true, entregados, fallidos }
    },
    [append, onDelivered],
  )

  const split = useCallback(
    async (source: RpaSource, options: SplitOptions) => {
      await run(async () => {
        const sheet = await parseWorkbook(await readSource(source))

        // Igual que en la app de escritorio: los huecos de la primera columna
        // se rellenan con el valor de arriba antes de repartir
        const filled = fillFirstColumn(sheet.rows)

        // Las partes salen con las columnas de la plantilla, no con las cuatro
        // que trae la base plana: las demás las llena el robot
        const data = options.template
          ? applyTemplate(options.template, filled)
          : { ...sheet, rows: filled }

        const rows = data.rows

        const sizes = calcularTamanos(rows.length, options.mode, options.value)
        const parts = splitBySizes(rows, sizes)
        const rpaColumn = findRpaColumn(data.headers)

        if (options.template) {
          append(
            `Plantilla: ${options.template.name} — ` +
              `${options.template.headers.length} columnas.`,
          )
        }

        append(
          `Total de registros: ${rows.length}. Se generarán ${parts.length} ` +
            'archivo(s): ' +
            sizes.map((size, index) => `${rpaFor(index)}=${size}`).join(', '),
        )

        if (rpaColumn < 0) {
          append(
            'AVISO: no hay columna «RPA»; las partes salen sin marcar.',
          )
        }

        const base = safeFileName(stripExtension(source.name))

        // JSZip solo hace falta para el .zip, y solo si se pidió: cuando las
        // partes van al buzón nadie las baja, así que ni se carga la librería
        const zip = options.download
          ? new (await import('jszip')).default()
          : null

        const generados: RpaResult['generados'] = []
        const files: { name: string; blob: Blob; rpa: string }[] = []

        for (const [index, part] of parts.entries()) {
          // El robot al que va la parte es el mismo que la marca: la parte
          // número 1 lleva «RPA1» en su columna y entra por RPA1/entrada
          const label = rpaFor(index)
          const name = `${base}_${label}.${options.format}`

          const blob = await toBlob(
            data,
            markRpaColumn(part, rpaColumn, label),
            options.format,
            options.template,
          )

          zip?.file(name, blob)
          files.push({ name, blob, rpa: label })
          generados.push({ name, rows: part.length })
          append(`GENERADO: ${name} con ${part.length} registros.`)

          // El último 10% queda para el zip, el buzón y la subida
          setProgress(Math.round(((index + 1) / parts.length) * 90))
        }

        // El .zip es para llevárselas a mano. Repartiendo al buzón sobra, así
        // que se puede apagar y ahorrarse la descarga
        if (zip) {
          saveBlob(
            await zip.generateAsync({ type: 'blob' }),
            `${base} - ${parts.length} RPA.zip`,
          )
        }

        const buzon = options.buzon ? await deliverAll(files) : SIN_BUZON

        const intentoSubida = options.upload && Boolean(source.itemId)

        const fallidos = intentoSubida
          ? await uploadAll(source.itemId as string, files)
          : []

        return {
          generados,
          subidos: intentoSubida ? files.length - fallidos.length : 0,
          fallidos,
          intentoSubida,
          buzon,
        }
      })
    },
    [append, deliverAll, readSource, run, uploadAll],
  )

  const merge = useCallback(
    async (sources: RpaSource[], options: MergeOptions) => {
      await run(async () => {
        if (sources.length === 0) {
          throw new Error('Agrega al menos un archivo para unir.')
        }

        const sheets: SheetData[] = []

        for (const [index, source] of sources.entries()) {
          const sheet = await parseWorkbook(await readSource(source))

          sheets.push(sheet)
          append(`Leído: ${source.name} (${sheet.rows.length} filas)`)

          // El último 10% queda para el archivo final y la subida
          setProgress(Math.round(((index + 1) / sources.length) * 90))
        }

        const joined = mergeSheets(sheets)

        // El archivo unido también sale con las columnas de la plantilla, para
        // que quede igual que las partes de las que salió
        const merged = options.template
          ? applyTemplate(options.template, joined.rows)
          : joined

        if (options.template) {
          append(
            `Plantilla: ${options.template.name} — ` +
              `${options.template.headers.length} columnas.`,
          )
        }

        // El resultado se llama como la base original: se le quita el _RPAn
        const base = safeFileName(mergedBaseName(stripExtension(sources[0].name)))
        const name = `${base}.${options.format}`

        const blob = await toBlob(
          merged,
          merged.rows,
          options.format,
          options.template,
        )

        saveBlob(blob, name)
        append(`GENERADO: ${name} con ${merged.rows.length} registros totales.`)

        // Va junto al primer archivo de SharePoint de la lista: los del equipo
        // no tienen carpeta a la que volver
        const target = sources.find((source) => source.itemId)?.itemId ?? null
        const intentoSubida = options.upload && Boolean(target)

        const fallidos = intentoSubida
          ? await uploadAll(target as string, [{ name, blob }])
          : []

        return {
          generados: [{ name, rows: merged.rows.length }],
          subidos: intentoSubida && fallidos.length === 0 ? 1 : 0,
          fallidos,
          intentoSubida,
          // Unir no reparte: lo unido vuelve a Base Plana, no a un robot
          buzon: SIN_BUZON,
        }
      })
    },
    [append, readSource, run, uploadAll],
  )

  return {
    busy,
    progress,
    log,
    error,
    result,
    reset,
    countRows,
    split,
    merge,
  }
}
