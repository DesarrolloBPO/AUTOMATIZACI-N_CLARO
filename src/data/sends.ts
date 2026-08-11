export type Channel = 'SMS' | 'WhatsApp'

export type SendGroup = 'RECUPERACIONES' | 'OUT'

export interface SendRecord {
  id: number
  date: string
  channel: Channel
  time: string
  group: SendGroup
  quantity: number
}

export const sends: SendRecord[] = [
  {
    id: 1,
    date: '2026-08-10',
    channel: 'WhatsApp',
    time: '08:32:15',
    group: 'RECUPERACIONES',
    quantity: 1250,
  },
  {
    id: 2,
    date: '2026-08-10',
    channel: 'SMS',
    time: '09:15:42',
    group: 'OUT',
    quantity: 850,
  },
  {
    id: 3,
    date: '2026-08-10',
    channel: 'WhatsApp',
    time: '10:02:11',
    group: 'OUT',
    quantity: 2400,
  },
  {
    id: 4,
    date: '2026-08-09',
    channel: 'SMS',
    time: '11:20:30',
    group: 'RECUPERACIONES',
    quantity: 620,
  },
  {
    id: 5,
    date: '2026-08-09',
    channel: 'WhatsApp',
    time: '14:05:18',
    group: 'OUT',
    quantity: 1800,
  },
  {
    id: 6,
    date: '2026-08-08',
    channel: 'SMS',
    time: '15:42:05',
    group: 'RECUPERACIONES',
    quantity: 430,
  },
]