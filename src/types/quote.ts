export type TemplateId = 'clasica' | 'minimalista' | 'tecnico' | 'industrial' | 'eventos'

export type ItemCategory = 'mano_obra' | 'repuestos'

export interface BusinessConfig {
  nombre: string
  rut: string
  giro: string
  direccion: string
  telefono: string
  correo: string
  banco: string
  tipoCuenta: string
  numeroCuenta: string
  logoBase64: string | null
  accentColor: string
  folioCorrelativo: number
}

export interface ClientInfo {
  nombre: string
  rut: string
  contacto: string
  telefono: string
  correo: string
  direccion: string
}

export interface QuoteItem {
  id: string
  descripcion: string
  cantidad: number
  unidad: string
  valorUnitario: number
  categoria: ItemCategory
}

export interface TemplateExtras {
  // Servicios Técnicos / Mantención
  garantia: string
  observacionesTecnicas: string
  // Industrial / Obra / Maestranza
  ordenCompra: string
  plazo: string
  condicionesPago: string
  lugar: string
  // Eventos / Packs
  fechaEvento: string
  numeroPersonas: string
  porcentajeAbono: number
}

export interface QuoteData {
  folio: string
  fecha: string
  validez: string
  incluirIva: boolean
  observaciones: string
  templateId: TemplateId
  client: ClientInfo
  items: QuoteItem[]
  extras: TemplateExtras
}

export interface QuoteTotals {
  neto: number
  iva: number
  total: number
}

export interface TemplateMeta {
  id: TemplateId
  nombre: string
  subtitulo: string
  accentHex: string
  badge: string
}

export const TEMPLATES_META: TemplateMeta[] = [
  {
    id: 'clasica',
    nombre: 'Clásica Corporativa',
    subtitulo: 'Formal azul marino con datos bancarios al pie',
    accentHex: '#1e3a8a',
    badge: 'Empresas',
  },
  {
    id: 'minimalista',
    nombre: 'Minimalista Emprendedor',
    subtitulo: 'Blanco puro, limpio y legible en celular/WhatsApp',
    accentHex: '#18181b',
    badge: 'Ágil',
  },
  {
    id: 'tecnico',
    nombre: 'Servicios Técnicos',
    subtitulo: 'Separa Mano de Obra, Repuestos y Garantía',
    accentHex: '#d97706',
    badge: 'Mantención',
  },
  {
    id: 'industrial',
    nombre: 'Industrial / Obra',
    subtitulo: 'Planilla técnica con OC, plazo y doble firma',
    accentHex: '#334155',
    badge: 'Maestranza',
  },
  {
    id: 'eventos',
    nombre: 'Eventos / Packs',
    subtitulo: 'Estilo editorial crema con abono 50% y saldo',
    accentHex: '#7c5c43',
    badge: 'Eventos',
  },
]
