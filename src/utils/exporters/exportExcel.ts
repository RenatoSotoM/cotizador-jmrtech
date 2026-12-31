import * as XLSX from 'xlsx'
import type { BusinessConfig, QuoteData } from '../../types/quote'
import { TEMPLATES_META } from '../../types/quote'
import {
  calculateItemTotal,
  calculateTotals,
  formatCLP,
  formatDateCL,
  sanitizeFileName,
} from '../formatters'

export function exportQuoteToExcel(quote: QuoteData, business: BusinessConfig): void {
  const totals = calculateTotals(quote.items, quote.incluirIva)
  const templateName = TEMPLATES_META.find((t) => t.id === quote.templateId)?.nombre ?? 'Estándar'
  const isTecnico = quote.templateId === 'tecnico'

  const rows: (string | number)[][] = [
    [business.nombre || 'Tu Negocio / Empresa', '', '', '', `COTIZACIÓN N° ${quote.folio}`],
    [
      [business.rut ? `RUT: ${business.rut}` : '', business.giro].filter(Boolean).join(' · '),
      '',
      '',
      '',
      `Fecha: ${formatDateCL(quote.fecha)}`,
    ],
    [
      [business.telefono, business.correo, business.direccion].filter(Boolean).join(' · '),
      '',
      '',
      '',
      `Validez: ${quote.validez || '15 días'}`,
    ],
    ['', '', '', '', `Plantilla: ${templateName}`],
    [],
    ['DATOS DEL CLIENTE'],
    ['Nombre / Razón Social:', quote.client.nombre || '—', '', 'RUT:', quote.client.rut || '—'],
    ['Contacto:', quote.client.contacto || '—', '', 'Teléfono:', quote.client.telefono || '—'],
    ['Correo:', quote.client.correo || '—', '', 'Dirección:', quote.client.direccion || '—'],
    [],
  ]

  if (quote.templateId === 'industrial') {
    rows.push(
      ['CONDICIONES TÉCNICAS / OBRA'],
      ['N° Orden de Compra:', quote.extras.ordenCompra || 'Por emitir', '', 'Plazo:', quote.extras.plazo || '—'],
      ['Condiciones de pago:', quote.extras.condicionesPago || '—', '', 'Lugar / Faena:', quote.extras.lugar || '—'],
      [],
    )
  } else if (quote.templateId === 'eventos') {
    rows.push(
      ['DETALLES DEL EVENTO'],
      [
        'Fecha evento:',
        quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
        '',
        'N° Personas:',
        quote.extras.numeroPersonas || 'Por confirmar',
      ],
      [],
    )
  } else if (quote.templateId === 'tecnico') {
    rows.push(['GARANTÍA:', quote.extras.garantia || '90 días por mano de obra'], [])
  }

  // Table header
  if (isTecnico) {
    rows.push(['#', 'Categoría', 'Descripción', 'Cantidad', 'Unidad', 'Valor Unitario (CLP)', 'Subtotal (CLP)'])
  } else {
    rows.push(['#', 'Descripción', 'Cantidad', 'Unidad', 'Valor Unitario (CLP)', 'Subtotal (CLP)'])
  }

  quote.items.forEach((item, idx) => {
    const subtotal = calculateItemTotal(item)
    if (isTecnico) {
      rows.push([
        idx + 1,
        item.categoria === 'repuestos' ? 'Repuestos / Materiales' : 'Mano de Obra',
        item.descripcion || 'Sin descripción',
        item.cantidad,
        item.unidad || 'un',
        item.valorUnitario,
        subtotal,
      ])
    } else {
      rows.push([
        idx + 1,
        item.descripcion || 'Sin descripción',
        item.cantidad,
        item.unidad || 'un',
        item.valorUnitario,
        subtotal,
      ])
    }
  })

  rows.push([])

  const emptyCols = isTecnico ? ['', '', '', '', ''] : ['', '', '', '']
  rows.push([...emptyCols, 'Subtotal Neto (CLP)', totals.neto])
  if (quote.incluirIva) {
    rows.push([...emptyCols, 'IVA 19% (CLP)', totals.iva])
  }
  rows.push([...emptyCols, 'TOTAL (CLP)', totals.total])

  if (quote.templateId === 'eventos') {
    const pct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
    const abono = Math.round((totals.total * pct) / 100)
    rows.push([...emptyCols, `Abono reserva (${pct}%)`, abono])
    rows.push([...emptyCols, `Saldo (${100 - pct}%)`, totals.total - abono])
  }

  rows.push([])
  if (quote.observaciones.trim()) {
    rows.push(['Observaciones:', quote.observaciones])
  }
  if (quote.templateId === 'tecnico' && quote.extras.observacionesTecnicas.trim()) {
    rows.push(['Observaciones técnicas:', quote.extras.observacionesTecnicas])
  }
  if (business.banco || business.numeroCuenta) {
    rows.push([
      'Datos bancarios:',
      `${business.banco} · ${business.tipoCuenta} · N° ${business.numeroCuenta} (${formatCLP(totals.total)})`,
    ])
  }

  const ws = XLSX.utils.aoa_to_sheet(rows)
  ws['!cols'] = isTecnico
    ? [{ wch: 5 }, { wch: 22 }, { wch: 38 }, { wch: 10 }, { wch: 10 }, { wch: 20 }, { wch: 20 }]
    : [{ wch: 6 }, { wch: 42 }, { wch: 11 }, { wch: 10 }, { wch: 20 }, { wch: 20 }]

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, `Cotizacion_${quote.folio}`)

  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  XLSX.writeFile(wb, `Cotizacion_${quote.folio}${clientSlug}.xlsx`)
}
