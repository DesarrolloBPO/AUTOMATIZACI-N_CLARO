export type DocumentStatus = 'success' | 'pending' | 'error'

export interface DocumentItem {
  id: string
  name: string
  user: string
  date: string
  time: string
  status: DocumentStatus
  size: string
  location: string
}

export const documents: DocumentItem[] = [
  {
    id: 'SP-0001',
    name: 'reporte_clientes.xlsx',
    user: 'Juan Pérez',
    date: '10/08/2026',
    time: '08:32:15',
    status: 'success',
    size: '2.4 MB',
    location: 'Reportes / 2026',
  },
  {
    id: 'SP-0002',
    name: 'clientes.csv',
    user: 'Pedro Gómez',
    date: '10/08/2026',
    time: '09:15:42',
    status: 'success',
    size: '845 KB',
    location: 'Clientes',
  },
  {
    id: 'SP-0003',
    name: 'facturas_agosto.zip',
    user: 'María Rodríguez',
    date: '10/08/2026',
    time: '10:02:11',
    status: 'error',
    size: '18.2 MB',
    location: 'Facturas / Agosto',
  },
  {
    id: 'SP-0004',
    name: 'inventario.xlsx',
    user: 'Carlos López',
    date: '10/08/2026',
    time: '10:18:36',
    status: 'pending',
    size: '1.7 MB',
    location: 'Inventario',
  },
]