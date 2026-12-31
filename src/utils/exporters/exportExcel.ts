import * as XLSX from 'xlsx'
import type { BusinessConfig, QuoteData, QuoteItem } from '../../types/quote'
import { TEMPLATES_META } from '../../types/quote'
import {
  calculateItemTotal,
  calculateTotals,
  formatDateCL,
  sanitizeFileName,
} from '../formatters'

function setFormulaCell(
  ws: XLSX.WorkSheet,
  r: number,
  c: number,
  formula: string,
  fallbackValue: number,
  numFmt?: string,
) {
  const addr = XLSX.utils.encode_cell({ r, c })
  ws[addr] = { t: 'n', f: formula, v: fallbackValue, ...(numFmt ? { z: numFmt } : {}) }
}

export function exportQuoteToExcel(quote: QuoteData, business: BusinessConfig): void {
  const totals = calculateTotals(quote.items, quote.incluirIva)
  const templateName = TEMPLATES_META.find((t) => t.id === quote.templateId)?.nombre ?? 'Estándar'
  const merges: XLSX.Range[] = []
  const rows: (string | number)[][] = []

  const addMergedRow = (
    leftText: string,
    rightText = '',
    splitAt = 3, // A:D left (0..3), E:F right (4..5)
  ) => {
    const r = rows.length
    const row = ['', '', '', '', '', '']
    row[0] = leftText
    if (rightText) row[splitAt + 1] = rightText
    rows.push(row)
    merges.push({ s: { r, c: 0 }, e: { r, c: splitAt } })
    merges.push({ s: { r, c: splitAt + 1 }, e: { r, c: 5 } })
    return r
  }

  const addPairRow = (label1: string, val1: string, label2: string, val2: string) => {
    const r = rows.length
    rows.push([label1, '', val1, label2, val2, ''])
    merges.push({ s: { r, c: 0 }, e: { r, c: 1 } })
    merges.push({ s: { r, c: 4 }, e: { r, c: 5 } })
    return r
  }

  // 1. Header adapted to business + quote folio
  addMergedRow(business.nombre || 'Tu Negocio / Empresa', `COTIZACIÓN N° ${quote.folio}`)
  addMergedRow(
    [business.rut ? `RUT: ${business.rut}` : '', business.giro].filter(Boolean).join(' · ') || '—',
    `Fecha emisión: ${formatDateCL(quote.fecha)}`,
  )
  addMergedRow(
    [business.telefono, business.correo, business.direccion].filter(Boolean).join(' · ') || '—',
    `Validez: ${quote.validez || '15 días'} · ${templateName}`,
  )
  rows.push([])

  // 2. Client section
  addMergedRow('DATOS DEL CLIENTE', '', 5)
  addPairRow('Cliente / Razón Social:', quote.client.nombre || '—', 'RUT:', quote.client.rut || '—')
  addPairRow('Contacto / Atención:', quote.client.contacto || '—', 'Teléfono:', quote.client.telefono || '—')
  addPairRow('Correo electrónico:', quote.client.correo || '—', 'Dirección:', quote.client.direccion || '—')
  rows.push([])

  // 3. Template-specific metadata section
  if (quote.templateId === 'industrial') {
    addMergedRow('CONDICIONES TÉCNICAS / OBRA', '', 5)
    addPairRow(
      'N° Orden de Compra:',
      quote.extras.ordenCompra || 'Por emitir',
      'Plazo entrega:',
      quote.extras.plazo || 'A convenir',
    )
    addPairRow(
      'Condiciones de pago:',
      quote.extras.condicionesPago || 'Contado',
      'Lugar / Faena:',
      quote.extras.lugar || quote.client.direccion || 'Por definir',
    )
    rows.push([])
  } else if (quote.templateId === 'eventos') {
    addMergedRow('DETALLES DEL EVENTO / PACK', '', 5)
    addPairRow(
      'Fecha del evento:',
      quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
      'N° Personas:',
      quote.extras.numeroPersonas || 'Por confirmar',
    )
    rows.push([])
  } else if (quote.templateId === 'tecnico') {
    addMergedRow('SERVICIO TÉCNICO Y GARANTÍA', '', 5)
    addPairRow(
      'Garantía:',
      quote.extras.garantia || '90 días por mano de obra',
      'Obs. Técnicas:',
      quote.extras.observacionesTecnicas || '—',
    )
    rows.push([])
  }

  // 4. Items table (separated by category for Tecnico, unified for others)
  const itemRowIndices: number[] = []
  const pushItemsTable = (sectionTitle: string | null, items: QuoteItem[]) => {
    if (sectionTitle) {
      addMergedRow(sectionTitle, '', 5)
    }
    rows.push(['#', 'Descripción', 'Cantidad', 'Unidad', 'Valor Unitario', 'Subtotal'])
    if (items.length === 0) {
      const r = rows.length
      rows.push(['—', 'Sin ítems en esta sección', 0, 'un', 0, 0])
      itemRowIndices.push(r)
      return
    }
    items.forEach((item, idx) => {
      const r = rows.length
      const sub = calculateItemTotal(item)
      rows.push([
        idx + 1,
        item.descripcion || 'Sin descripción',
        item.cantidad,
        item.unidad || 'un',
        item.valorUnitario,
        sub,
      ])
      itemRowIndices.push(r)
    })
  }

  if (quote.templateId === 'tecnico') {
    const labor = quote.items.filter((i) => i.categoria !== 'repuestos')
    const parts = quote.items.filter((i) => i.categoria === 'repuestos')
    pushItemsTable('1. MANO DE OBRA / SERVICIO TÉCNICO', labor)
    rows.push([])
    pushItemsTable('2. REPUESTOS / MATERIALES', parts)
  } else {
    pushItemsTable(null, quote.items)
  }

  rows.push([])

  // 5. Totals with live Excel formulas
  const netoRow = rows.length
  rows.push(['', '', '', '', 'Subtotal Neto', totals.neto])

  let ivaRow = -1
  if (quote.incluirIva) {
    ivaRow = rows.length
    rows.push(['', '', '', '', 'IVA (19%)', totals.iva])
  }

  const totalRow = rows.length
  rows.push(['', '', '', '', 'TOTAL', totals.total])

  let abonoRow = -1
  let saldoRow = -1
  const abonoPct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
  if (quote.templateId === 'eventos') {
    const abono = Math.round((totals.total * abonoPct) / 100)
    abonoRow = rows.length
    rows.push(['', '', '', '', `Abono reserva (${abonoPct}%)`, abono])
    saldoRow = rows.length
    rows.push(['', '', '', '', `Saldo (${100 - abonoPct}%)`, totals.total - abono])
  }

  // 6. Footer notes & Bank details
  rows.push([])
  if (quote.observaciones.trim()) {
    addPairRow('Observaciones:', quote.observaciones, '', '')
    merges.pop() // remove second pair merge so value spans C:F
    merges.push({ s: { r: rows.length - 1, c: 2 }, e: { r: rows.length - 1, c: 5 } })
  }
  if (business.banco || business.numeroCuenta) {
    const bankText = [
      business.banco,
      business.tipoCuenta,
      business.numeroCuenta ? `N° ${business.numeroCuenta}` : '',
      business.rut ? `RUT ${business.rut}` : '',
    ]
      .filter(Boolean)
      .join(' · ')
    rows.push(['Datos bancarios:', '', bankText, '', '', ''])
    const r = rows.length - 1
    merges.push({ s: { r, c: 0 }, e: { r, c: 1 } })
    merges.push({ s: { r, c: 2 }, e: { r, c: 5 } })
  }

  const ws = XLSX.utils.aoa_to_sheet(rows)
  ws['!merges'] = merges
  ws['!cols'] = [
    { wch: 6 },  // A: #
    { wch: 42 }, // B: Descripción
    { wch: 16 }, // C: Cantidad / Valor cliente
    { wch: 14 }, // D: Unidad / Etiqueta 2
    { wch: 20 }, // E: Valor Unitario / Valor 2
    { wch: 20 }, // F: Subtotal
  ]

  // Apply currency formatting & dynamic Excel formulas
  const clpFmt = '$ #,##0'
  itemRowIndices.forEach((r) => {
    const unitAddr = XLSX.utils.encode_cell({ r, c: 4 })
    if (ws[unitAddr]) ws[unitAddr].z = clpFmt
    const qtyRef = XLSX.utils.encode_cell({ r, c: 2 })
    const unitRef = XLSX.utils.encode_cell({ r, c: 4 })
    const subVal = typeof ws[XLSX.utils.encode_cell({ r, c: 5 })]?.v === 'number'
      ? (ws[XLSX.utils.encode_cell({ r, c: 5 })].v as number)
      : 0
    setFormulaCell(ws, r, 5, `ROUND(${qtyRef}*${unitRef},0)`, subVal, clpFmt)
  })

  if (itemRowIndices.length > 0) {
    const sumRefs = itemRowIndices.map((r) => XLSX.utils.encode_cell({ r, c: 5 })).join('+')
    setFormulaCell(ws, netoRow, 5, sumRefs, totals.neto, clpFmt)
  }

  const netoRef = XLSX.utils.encode_cell({ r: netoRow, c: 5 })
  if (ivaRow >= 0) {
    setFormulaCell(ws, ivaRow, 5, `ROUND(${netoRef}*0.19,0)`, totals.iva, clpFmt)
    const ivaRef = XLSX.utils.encode_cell({ r: ivaRow, c: 5 })
    setFormulaCell(ws, totalRow, 5, `${netoRef}+${ivaRef}`, totals.total, clpFmt)
  } else {
    setFormulaCell(ws, totalRow, 5, netoRef, totals.total, clpFmt)
  }

  if (abonoRow >= 0 && saldoRow >= 0) {
    const totalRef = XLSX.utils.encode_cell({ r: totalRow, c: 5 })
    const abonoRef = XLSX.utils.encode_cell({ r: abonoRow, c: 5 })
    const abono = Math.round((totals.total * abonoPct) / 100)
    setFormulaCell(ws, abonoRow, 5, `ROUND(${totalRef}*${abonoPct / 100},0)`, abono, clpFmt)
    setFormulaCell(ws, saldoRow, 5, `${totalRef}-${abonoRef}`, totals.total - abono, clpFmt)
  }

  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, `Cotizacion_${quote.folio}`)

  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  XLSX.writeFile(wb, `Cotizacion_${quote.folio}${clientSlug}.xlsx`)
}
