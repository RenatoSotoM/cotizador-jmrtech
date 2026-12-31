import type { BusinessConfig, ClientInfo, QuoteData } from '../../types/quote'

export function hasBankDetails(business: BusinessConfig): boolean {
  return Boolean(business.banco.trim() || business.tipoCuenta.trim() || business.numeroCuenta.trim())
}

export function getDisplayBusinessName(business: BusinessConfig): string {
  return business.nombre.trim() || 'Tu Negocio / Empresa'
}

export function getDisplayClientName(client: ClientInfo): string {
  return client.nombre.trim() || 'Cliente por definir'
}

export function getValidItems(quote: QuoteData) {
  return quote.items.filter(
    (item) => item.descripcion.trim() !== '' || item.valorUnitario > 0 || item.cantidad > 0,
  )
}

export function formatBankLine(business: BusinessConfig): string {
  const parts = [business.banco, business.tipoCuenta, business.numeroCuenta ? `N° ${business.numeroCuenta}` : '']
    .map((p) => p.trim())
    .filter(Boolean)
  return parts.join(' · ')
}
