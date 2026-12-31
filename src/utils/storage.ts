import type { BusinessConfig, QuoteData, QuoteItem } from '../types/quote'
import { formatFolio, getTodayISO } from './formatters'

const BUSINESS_STORAGE_KEY = 'jmr_cotizador_business_v1'
const DRAFT_STORAGE_KEY = 'jmr_cotizador_draft_v1'

export const DEFAULT_BUSINESS_CONFIG: BusinessConfig = {
  nombre: '',
  rut: '',
  giro: '',
  direccion: '',
  telefono: '',
  correo: '',
  banco: '',
  tipoCuenta: '',
  numeroCuenta: '',
  logoBase64: null,
  accentColor: '#1e3a8a',
  folioCorrelativo: 1,
}

export function createEmptyItem(categoria: QuoteItem['categoria'] = 'mano_obra'): QuoteItem {
  return {
    id: `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`,
    descripcion: '',
    cantidad: 1,
    unidad: 'un',
    valorUnitario: 0,
    categoria,
  }
}

export function createDefaultQuote(folioNumber = 1): QuoteData {
  return {
    folio: formatFolio(folioNumber),
    fecha: getTodayISO(),
    validez: '15 días',
    incluirIva: true,
    observaciones: '',
    templateId: 'clasica',
    client: {
      nombre: '',
      rut: '',
      contacto: '',
      telefono: '',
      correo: '',
      direccion: '',
    },
    items: [createEmptyItem('mano_obra')],
    extras: {
      garantia: '90 días por mano de obra',
      observacionesTecnicas: '',
      ordenCompra: '',
      plazo: '5 días hábiles',
      condicionesPago: '50% anticipo / 50% contra entrega',
      lugar: '',
      fechaEvento: '',
      numeroPersonas: '',
      porcentajeAbono: 50,
    },
  }
}

export function loadBusinessConfig(): BusinessConfig {
  try {
    const raw = localStorage.getItem(BUSINESS_STORAGE_KEY)
    if (!raw) return { ...DEFAULT_BUSINESS_CONFIG }
    const parsed = JSON.parse(raw) as Partial<BusinessConfig>
    return {
      ...DEFAULT_BUSINESS_CONFIG,
      ...parsed,
      folioCorrelativo:
        typeof parsed.folioCorrelativo === 'number' && parsed.folioCorrelativo >= 1
          ? Math.floor(parsed.folioCorrelativo)
          : 1,
      logoBase64: typeof parsed.logoBase64 === 'string' ? parsed.logoBase64 : null,
    }
  } catch {
    return { ...DEFAULT_BUSINESS_CONFIG }
  }
}

export function saveBusinessConfig(config: BusinessConfig): void {
  try {
    localStorage.setItem(BUSINESS_STORAGE_KEY, JSON.stringify(config))
  } catch {
    // Ignore quota errors gracefully
  }
}

export function resetBusinessConfig(): BusinessConfig {
  try {
    localStorage.removeItem(BUSINESS_STORAGE_KEY)
  } catch {
    // Ignore storage errors
  }
  return { ...DEFAULT_BUSINESS_CONFIG }
}

export function loadDraftQuote(fallbackFolio = 1): QuoteData {
  try {
    const raw = localStorage.getItem(DRAFT_STORAGE_KEY)
    if (!raw) return createDefaultQuote(fallbackFolio)
    const parsed = JSON.parse(raw) as Partial<QuoteData>
    const base = createDefaultQuote(fallbackFolio)
    return {
      ...base,
      ...parsed,
      client: { ...base.client, ...(parsed.client ?? {}) },
      extras: { ...base.extras, ...(parsed.extras ?? {}) },
      items:
        Array.isArray(parsed.items) && parsed.items.length > 0
          ? parsed.items.map((it) => ({
              ...createEmptyItem(),
              ...it,
              categoria: it.categoria === 'repuestos' ? 'repuestos' : 'mano_obra',
            }))
          : base.items,
    }
  } catch {
    return createDefaultQuote(fallbackFolio)
  }
}

export function saveDraftQuote(quote: QuoteData): void {
  try {
    localStorage.setItem(DRAFT_STORAGE_KEY, JSON.stringify(quote))
  } catch {
    // Ignore quota errors gracefully
  }
}

export function parseImportedConfigJson(jsonText: string): BusinessConfig {
  const parsed = JSON.parse(jsonText) as Partial<BusinessConfig>
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new Error('El archivo JSON no tiene un formato de configuración válido.')
  }
  return {
    ...DEFAULT_BUSINESS_CONFIG,
    nombre: typeof parsed.nombre === 'string' ? parsed.nombre : '',
    rut: typeof parsed.rut === 'string' ? parsed.rut : '',
    giro: typeof parsed.giro === 'string' ? parsed.giro : '',
    direccion: typeof parsed.direccion === 'string' ? parsed.direccion : '',
    telefono: typeof parsed.telefono === 'string' ? parsed.telefono : '',
    correo: typeof parsed.correo === 'string' ? parsed.correo : '',
    banco: typeof parsed.banco === 'string' ? parsed.banco : '',
    tipoCuenta: typeof parsed.tipoCuenta === 'string' ? parsed.tipoCuenta : '',
    numeroCuenta: typeof parsed.numeroCuenta === 'string' ? parsed.numeroCuenta : '',
    logoBase64: typeof parsed.logoBase64 === 'string' ? parsed.logoBase64 : null,
    accentColor:
      typeof parsed.accentColor === 'string' && /^#[0-9a-fA-F]{6}$/.test(parsed.accentColor)
        ? parsed.accentColor
        : DEFAULT_BUSINESS_CONFIG.accentColor,
    folioCorrelativo:
      typeof parsed.folioCorrelativo === 'number' && parsed.folioCorrelativo >= 1
        ? Math.floor(parsed.folioCorrelativo)
        : 1,
  }
}
