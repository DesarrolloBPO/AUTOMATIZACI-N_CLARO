import { useCallback, useEffect, useState } from 'react'

import type { BulkSendError, TimeSource } from '../services/realbot'

const STORAGE_KEY = 'seguimiento-mensajes'

/** Lo que el usuario agrega sobre un archivo de SharePoint */
export interface TrackingEntry {
  done: boolean
  /** Momento en que se marcó como listo */
  doneAt: string | null
  /**
   * Hora real del envío, tomada de la plataforma que lo mandó (RealBot en
   * WhatsApp). Cuando existe, manda sobre doneAt: el marcado puede hacerse
   * horas después de que la base salió.
   */
  sentAt: string | null
  /** De dónde salió sentAt: ver TimeSource */
  timeSource: TimeSource | null
  /** Envío de la plataforma del que salió sentAt, para poder rastrearlo */
  jobId: string | null
  /** Destinatarios que la plataforma no logró enviar */
  errorCount: number | null
  /** Cuáles fueron, con su motivo; vacío cuando salieron todos */
  errorRows: BulkSendError[] | null
  /** Campaña escrita a mano; si es null se usa la deducida del nombre */
  campaign: string | null
  /** Filas del archivo, contadas al marcarlo como listo */
  quantity: number | null
}

export type TrackingMap = Record<string, TrackingEntry>

function readStorage(): TrackingMap {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)

    return raw ? (JSON.parse(raw) as TrackingMap) : {}
  } catch {
    // Un JSON corrupto no debe tumbar la app: se empieza de cero
    return {}
  }
}

const emptyEntry: TrackingEntry = {
  done: false,
  doneAt: null,
  sentAt: null,
  timeSource: null,
  jobId: null,
  errorCount: null,
  errorRows: null,
  campaign: null,
  quantity: null,
}

/** Lo que la plataforma de envío reporta sobre una base ya enviada */
export interface SentInfo {
  sentAt: string
  timeSource: TimeSource
  jobId: string
  errorCount: number
  errorRows: BulkSendError[]
}

export interface Tracking {
  entries: TrackingMap
  get: (id: string) => TrackingEntry
  markDone: (
    id: string,
    quantity: number | null,
    sent?: SentInfo | null,
  ) => void
  unmarkDone: (id: string) => void
  setCampaign: (id: string, campaign: string) => void
  setQuantity: (id: string, quantity: number | null) => void
  clearAll: () => void
}

/**
 * Guarda el seguimiento en el navegador.
 * Es local a este equipo y a este navegador: otro usuario no ve lo que se
 * marcó aquí. Para compartirlo habría que escribirlo en columnas de SharePoint.
 */
export function useTracking(): Tracking {
  const [entries, setEntries] = useState<TrackingMap>(readStorage)

  useEffect(() => {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(entries))
  }, [entries])

  const update = useCallback(
    (id: string, changes: Partial<TrackingEntry>) => {
      setEntries((previous) => ({
        ...previous,
        [id]: { ...emptyEntry, ...previous[id], ...changes },
      }))
    },
    [],
  )

  const get = useCallback(
    (id: string) => entries[id] ?? emptyEntry,
    [entries],
  )

  const markDone = useCallback(
    (id: string, quantity: number | null, sent?: SentInfo | null) => {
      update(id, {
        done: true,
        doneAt: new Date().toISOString(),
        sentAt: sent?.sentAt ?? null,
        timeSource: sent?.timeSource ?? null,
        jobId: sent?.jobId ?? null,
        errorCount: sent?.errorCount ?? null,
        errorRows: sent?.errorRows ?? null,
        // Solo se pisa la cantidad si se pudo contar
        ...(quantity !== null ? { quantity } : {}),
      })
    },
    [update],
  )

  const unmarkDone = useCallback(
    (id: string) =>
      update(id, {
        done: false,
        doneAt: null,
        sentAt: null,
        timeSource: null,
        jobId: null,
        errorCount: null,
        errorRows: null,
      }),
    [update],
  )

  const setCampaign = useCallback(
    (id: string, campaign: string) =>
      update(id, { campaign: campaign.trim() || null }),
    [update],
  )

  const setQuantity = useCallback(
    (id: string, quantity: number | null) => update(id, { quantity }),
    [update],
  )

  const clearAll = useCallback(() => setEntries({}), [])

  return {
    entries,
    get,
    markDone,
    unmarkDone,
    setCampaign,
    setQuantity,
    clearAll,
  }
}
