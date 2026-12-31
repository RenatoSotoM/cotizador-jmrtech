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
  const merges: XLSX.Range[] = []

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
    ['Nombre / Razón Social:', '', quote.client.nombre || '—', '', 'RUT:', quote.client.rut || '—'],
    ['Contacto:', '', quote.client.contacto || '—', '', 'Teléfono:', quote.client.telefono || '—'],
    ['Correo:', '', quote.client.correo || '—', '', 'Dirección:', quote.client.direccion || '—'],
    [],
  ]

  // Merge header business info (A1:D1, A2:D2, A3:D3) & client labels (A7:B7, A8:B8, A9:B9)
  merges.push(
    { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 3 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 3 } },
    { s: { r: 5, c: 0 }, e: { r: 5, c: 3 } },
    { s: { r: 6, c: 0 }, e: { r: 6, c: 1 } },
    { s: { r: 6, c: 2 }, e: { r: 6, c: 3 } },
    { s: { r: 7, c: 0 }, e: { r: 7, c: 1 } },
    { s: { r: 7, c: 2 }, e: { r: 7, c: 3 } },
    { s: { r: 8, c: 0 }, e: { r: 8, c: 1 } },
    { s: { r: 8, c: 2 }, e: { r: 8, c: 3 } },
  )

  if (quote.templateId === 'industrial') {
    const startR = rows.length
    rows.push(
      ['CONDICIONES TÉCNICAS / OBRA'],
      ['N° Orden de Compra:', '', quote.extras.ordenCompra || 'Por emitir', '', 'Plazo:', quote.extras.plazo || '—'],
      ['Condiciones de pago:', '', quote.extras.condicionesPago || '—', '', 'Lugar / Faena:', quote.extras.lugar || '—'],
      [],
    )
    merges.push(
      { s: { r: startR, c: 0 }, e: { r: startR, c: 3 } },
      { s: { r: startR + 1, c: 0 }, e: { r: startR + 1, c: 1 } },
      { s: { r: startR + 1, c: 2 }, e: { r: startR + 1, c: 3 } },
      { s: { r: startR + 2, c: 0 }, e: { r: startR + 2, c: 1 } },
      { s: { r: startR + 2, c: 2 }, e: { r: startR + 2, c: 3 } },
    )
  } else if (quote.templateId === 'eventos') {
    const startR = rows.length
    rows.push(
      ['DETALLES DEL EVENTO'],
      [
        'Fecha evento:',
        '',
        quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
        '',
        'N° Personas:',
        quote.extras.numeroPersonas || 'Por confirmar',
      ],
      [],
    )
    merges.push(
      { s: { r: startR, c: 0 }, e: { r: startR, c: 3 } },
      { s: { r: startR + 1, c: 0 }, e: { r: startR + 1, c: 1 } },
      { s: { r: startR + 1, c: 2 }, e: { r: startR + 1, c: 3 } },
    )
  } else if (quote.templateId === 'tecnico') {
    const startR = rows.length
    rows.push(['Garantía:', '', quote.extras.garantia || '90 días por mano de obra'], [])
    merges.push(
      { s: { r: startR, c: 0 }, e: { r: startR, c: 1 } },
      { s: { r: startR, c: 2 }, e: { r: startR, c: 4 } },
    )
  }

  // Table header
  if (isTecnico) {
    rows.push(['#', 'Categoría', 'Descripción', 'Cantidad', 'Unidad', 'Valor Unitario (CLP)', 'Subtotal (CLP)'])
  } else {
    rows.push(['#', 'Descripción', 'Cantidad', 'Unidad', 'Valor Unitario (CLP)', 'Subtotal (CLP)'])
  }

  const itemsStartRow = rows.length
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
  const itemsEndRow = rows.length

  rows.push([])

  const emptyCols = isTecnico ? ['', '', '', '', ''] : ['', '', '', '']
  const totalsStartRow = rows.length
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
  const totalsEndRow = rows.length

  rows.push([])
  if (quote.observaciones.trim()) {
    const r = rows.length
    rows.push(['Observaciones:', '', quote.observaciones])
    merges.push({ s: { r, c: 0 }, e: { r, c: 1 } }, { s: { r, c: 2 }, e: { r, c: 5 } })
  }
  if (quote.templateId === 'tecnico' && quote.extras.observacionesTecnicas.trim()) {
    const r = rows.length
    rows.push(['Obs. técnicas:', '', quote.extras.observacionesTecnicas])
    merges.push({ s: { r, c: 0 }, e: { r, c: 1 } }, { s: { r, c: 2 }, e: { r, c: 5 } })
  }
  if (business.banco || business.numeroCuenta) {
    const r = rows.length
    rows.push([
      'Datos bancarios:',
      '',
      `${business.banco} · ${business.tipoCuenta} · N° ${business.numeroCuenta} (${formatCLP(totals.total)})`,
    ])
    merges.push({ s: { r, c: 0 }, e: { r, c: 1 } }, { s: { r, c: 2 }, e: { r, c: 5 } })
  }

  const ws = XLSX.utils.aoa_to_sheet(rows)
  ws['!merges'] = merges
  ws['!cols'] = isTecnico
    ? [{ wch: 6 }, { wch: 22 }, { wch: 36 }, { wch: 11 }, { wch: 12 }, { wch: 22 }, { wch: 20 }]
    : [{ wch: 6 }, { wch: 38 }, { wch: 12 }, { wch: 12 }, { wch: 22 }, { wch: 20 }]

  // Format CLP currency cells
  const priceCol = isTecnico ? 5 : 4
  const subtotalCol = isTecnico ? 6 : 5
  for (let r = itemsStartRow; r < itemsEndRow; r++) {
    for (const c of [priceCol, subtotalCol]) {
      const addr = XLSX.utils.encode_cell({ r, c })
      if (ws[addr] && typeof ws[addr].v === 'number') {
        ws[addr].z = '$ #,##0'
      }
    }
  }
  for (let r = totalsStartRow; r < totalsEndRow; r++) {
    const addr = XLSX.utils.encode_cell({ r, c: subtotalCol })
    if (ws[addr] && typeof ws[addr].v === 'number') {
      ws[addr].z = '$ #,##0'
    }
  }

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, `Cotizacion_${quote.folio}`)

  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  XLSX.writeFile(wb, `Cotizacion_${quote.folio}${clientSlug}.xlsx`)
}
