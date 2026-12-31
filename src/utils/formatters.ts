import type { QuoteItem, QuoteTotals } from '../types/quote'

const clpFormatter = new Intl.NumberFormat('es-CL', {
  style: 'currency',
  currency: 'CLP',
  maximumFractionDigits: 0,
})

export function formatCLP(value: number): string {
  const safe = Number.isFinite(value) ? Math.round(value) : 0
  return clpFormatter.format(safe)
}

export function formatFolio(num: number): string {
  const safe = Number.isFinite(num) && num >= 1 ? Math.floor(num) : 1
  return String(safe).padStart(4, '0')
}

export function getTodayISO(): string {
  const now = new Date()
  const year = now.getFullYear()
  const month = String(now.getMonth() + 1).padStart(2, '0')
  const day = String(now.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

export function formatDateCL(isoDate: string): string {
  if (!isoDate) return '—'
  const parts = isoDate.split('-')
  if (parts.length !== 3) return isoDate
  return `${parts[2]}/${parts[1]}/${parts[0]}`
}

export function calculateItemTotal(item: QuoteItem): number {
  const qty = Number.isFinite(item.cantidad) ? Math.max(0, item.cantidad) : 0
  const unit = Number.isFinite(item.valorUnitario) ? Math.max(0, item.valorUnitario) : 0
  return Math.round(qty * unit)
}

export function calculateTotals(items: QuoteItem[], incluirIva: boolean): QuoteTotals {
  const neto = items.reduce((acc, item) => acc + calculateItemTotal(item), 0)
  const iva = incluirIva ? Math.round(neto * 0.19) : 0
  const total = neto + iva
  return { neto, iva, total }
}

export function resizeImageToBase64(file: File, maxSize = 200): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onerror = () => reject(new Error('No se pudo leer el archivo de imagen.'))
    reader.onload = () => {
      const img = new Image()
      img.onerror = () => reject(new Error('El archivo seleccionado no es una imagen válida.'))
      img.onload = () => {
        const ratio = Math.min(maxSize / img.width, maxSize / img.height, 1)
        const targetW = Math.max(1, Math.round(img.width * ratio))
        const targetH = Math.max(1, Math.round(img.height * ratio))

        const canvas = document.createElement('canvas')
        canvas.width = targetW
        canvas.height = targetH
        const ctx = canvas.getContext('2d')
        if (!ctx) {
          reject(new Error('No se pudo inicializar el lienzo para comprimir el logo.'))
          return
        }
        ctx.clearRect(0, 0, targetW, targetH)
        ctx.drawImage(img, 0, 0, targetW, targetH)

        // Preserve transparency for PNG/SVG/WebP, otherwise compress as JPEG
        const keepPng = file.type === 'image/png' || file.type === 'image/svg+xml' || file.type === 'image/webp'
        const dataUrl = keepPng
          ? canvas.toDataURL('image/png')
          : canvas.toDataURL('image/jpeg', 0.85)
        resolve(dataUrl)
      }
      img.src = String(reader.result)
    }
    reader.readAsDataURL(file)
  })
}

export function sanitizeFileName(raw: string): string {
  return raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
}
