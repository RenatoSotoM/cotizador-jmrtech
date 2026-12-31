import {
  formatBankLine,
  getDisplayBusinessName,
  getDisplayClientName,
  hasBankDetails,
} from '../../components/templates/shared'
import type { BusinessConfig, QuoteData, QuoteItem, QuoteTotals, TemplateId } from '../../types/quote'
import { calculateTotals, formatDateCL } from '../formatters'

export interface TemplateVisualSpec {
  id: TemplateId
  name: string
  fontFamily: string
  pageBgHex: string
  headerBgHex: string
  headerTextHex: string
  headerSubtextHex: string
  accentHex: string
  accentSoftHex: string
  accentSoftTextHex: string
  borderHex: string
  tableHeaderBgHex: string
  tableHeaderTextHex: string
  tableHeaderBorderHex: string
  rowBorderHex: string
  zebraBgHex: string
  cardBgHex: string
  cardBorderHex: string
  totalBgHex: string
  totalTextHex: string
  totalValueHex: string
}

export function getTemplateVisualSpec(templateId: TemplateId, businessAccent?: string): TemplateVisualSpec {
  switch (templateId) {
    case 'minimalista':
      return {
        id: 'minimalista',
        name: 'Minimalista Emprendedor',
        fontFamily: 'Calibri',
        pageBgHex: 'FFFFFF',
        headerBgHex: 'FFFFFF',
        headerTextHex: '18181B',
        headerSubtextHex: '71717A',
        accentHex: '18181B',
        accentSoftHex: 'F4F4F5',
        accentSoftTextHex: '18181B',
        borderHex: 'E4E4E7',
        tableHeaderBgHex: 'FFFFFF',
        tableHeaderTextHex: 'A1A1AA',
        tableHeaderBorderHex: '18181B',
        rowBorderHex: 'F4F4F5',
        zebraBgHex: 'FFFFFF',
        cardBgHex: 'FFFFFF',
        cardBorderHex: 'E4E4E7',
        totalBgHex: 'FFFFFF',
        totalTextHex: '18181B',
        totalValueHex: '18181B',
      }
    case 'tecnico':
      return {
        id: 'tecnico',
        name: 'Servicios Técnicos',
        fontFamily: 'Calibri',
        pageBgHex: 'FFFFFF',
        headerBgHex: '334155',
        headerTextHex: 'FFFFFF',
        headerSubtextHex: 'CBD5E1',
        accentHex: 'D97706',
        accentSoftHex: 'FEF3C7',
        accentSoftTextHex: '92400E',
        borderHex: 'CBD5E1',
        tableHeaderBgHex: 'F8FAFC',
        tableHeaderTextHex: '475569',
        tableHeaderBorderHex: 'CBD5E1',
        rowBorderHex: 'E2E8F0',
        zebraBgHex: 'FFFFFF',
        cardBgHex: 'F8FAFC',
        cardBorderHex: 'CBD5E1',
        totalBgHex: '334155',
        totalTextHex: 'FFFFFF',
        totalValueHex: 'FBBF24',
      }
    case 'industrial':
      return {
        id: 'industrial',
        name: 'Industrial / Obra',
        fontFamily: 'Calibri',
        pageBgHex: 'FFFFFF',
        headerBgHex: 'FFFFFF',
        headerTextHex: '0F172A',
        headerSubtextHex: '475569',
        accentHex: '1E293B',
        accentSoftHex: 'F1F5F9',
        accentSoftTextHex: '334155',
        borderHex: '334155',
        tableHeaderBgHex: '1E293B',
        tableHeaderTextHex: 'FFFFFF',
        tableHeaderBorderHex: '334155',
        rowBorderHex: 'CBD5E1',
        zebraBgHex: 'FFFFFF',
        cardBgHex: 'F1F5F9',
        cardBorderHex: '334155',
        totalBgHex: '1E293B',
        totalTextHex: 'FFFFFF',
        totalValueHex: 'FFFFFF',
      }
    case 'eventos':
      return {
        id: 'eventos',
        name: 'Eventos / Packs',
        fontFamily: 'Georgia',
        pageBgHex: 'FAF7F2',
        headerBgHex: 'FAF7F2',
        headerTextHex: '433022',
        headerSubtextHex: '78685A',
        accentHex: '7C5C43',
        accentSoftHex: 'F3EDE4',
        accentSoftTextHex: '433022',
        borderHex: 'D6CBBD',
        tableHeaderBgHex: 'FAF7F2',
        tableHeaderTextHex: '7C5C43',
        tableHeaderBorderHex: '7C5C43',
        rowBorderHex: 'E5DDD1',
        zebraBgHex: 'FAF7F2',
        cardBgHex: 'F3EDE4',
        cardBorderHex: 'E2D7C8',
        totalBgHex: 'FFFFFF',
        totalTextHex: '433022',
        totalValueHex: '433022',
      }
    case 'clasica':
    default: {
      const cleanAccent = (businessAccent || '').replace('#', '').toUpperCase()
      const accentBorder =
        cleanAccent && cleanAccent !== '1E3A8A' && /^[0-9A-F]{6}$/.test(cleanAccent) ? cleanAccent : '3B82F6'
      return {
        id: 'clasica',
        name: 'Clásica Corporativa',
        fontFamily: 'Calibri',
        pageBgHex: 'FFFFFF',
        headerBgHex: '1E3A8A',
        headerTextHex: 'FFFFFF',
        headerSubtextHex: 'DBEAFE',
        accentHex: accentBorder,
        accentSoftHex: 'EFF6FF',
        accentSoftTextHex: '1E3A8A',
        borderHex: 'CBD5E1',
        tableHeaderBgHex: 'EFF6FF',
        tableHeaderTextHex: '1E3A8A',
        tableHeaderBorderHex: '1E3A8A',
        rowBorderHex: 'E2E8F0',
        zebraBgHex: 'F8FAFC',
        cardBgHex: 'F8FAFC',
        cardBorderHex: 'E2E8F0',
        totalBgHex: '1E3A8A',
        totalTextHex: 'FFFFFF',
        totalValueHex: 'FFFFFF',
      }
    }
  }
}

export interface NormalizedQuoteExportModel {
  spec: TemplateVisualSpec
  businessName: string
  clientName: string
  formattedDate: string
  validityLabel: string
  hasBank: boolean
  bankLine: string
  totals: QuoteTotals
  laborItems: QuoteItem[]
  partItems: QuoteItem[]
  abonoPct: number
  abonoMonto: number
  saldoMonto: number
  formattedEventDate: string
}

export function buildQuoteExportModel(quote: QuoteData, business: BusinessConfig): NormalizedQuoteExportModel {
  const spec = getTemplateVisualSpec(quote.templateId, business.accentColor)
  const totals = calculateTotals(quote.items, quote.incluirIva)
  const abonoPct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
  const abonoMonto = Math.round((totals.total * abonoPct) / 100)
  const saldoMonto = totals.total - abonoMonto

  return {
    spec,
    businessName: getDisplayBusinessName(business),
    clientName: getDisplayClientName(quote.client),
    formattedDate: formatDateCL(quote.fecha),
    validityLabel: quote.validez || '15 días',
    hasBank: hasBankDetails(business),
    bankLine: formatBankLine(business),
    totals,
    laborItems: quote.items.filter((i) => i.categoria !== 'repuestos'),
    partItems: quote.items.filter((i) => i.categoria === 'repuestos'),
    abonoPct,
    abonoMonto,
    saldoMonto,
    formattedEventDate: quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
  }
}
