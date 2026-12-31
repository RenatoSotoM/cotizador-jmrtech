import { saveAs } from 'file-saver'
import * as XLSX from 'xlsx'
import type { BusinessConfig, QuoteData, QuoteItem } from '../../types/quote'
import { calculateItemTotal, sanitizeFileName } from '../formatters'
import { buildQuoteExportModel } from './templateSpecs'
import { applyStylesAndA4PrintSetup, XlsxStyleRegistry, type CellBorderSide } from './xlsxStyler'

const CLP_FMT = '$ #,##0'

function setFormulaCell(
  ws: XLSX.WorkSheet,
  r: number,
  c: number,
  formula: string,
  fallbackValue: number,
) {
  const addr = XLSX.utils.encode_cell({ r, c })
  ws[addr] = { t: 'n', f: formula, v: fallbackValue }
}

function estimateRowHeight(text: string, colWidthChars: number, basePt = 20): number {
  const lines = text.split('\n')
  let totalVisualLines = 0
  for (const line of lines) {
    totalVisualLines += Math.max(1, Math.ceil((line.length + 2) / Math.max(12, colWidthChars)))
  }
  return Math.max(basePt, totalVisualLines * 14 + 6)
}

export function exportQuoteToExcel(quote: QuoteData, business: BusinessConfig): void {
  const m = buildQuoteExportModel(quote, business)
  const { spec } = m
  const reg = new XlsxStyleRegistry(spec.fontFamily)

  const merges: XLSX.Range[] = []
  const rows: (string | number)[][] = []
  const rowHeights: { hpt: number }[] = []

  const thinBorder = (hex = spec.borderHex): CellBorderSide => ({ style: 'thin', color: hex })
  const medBorder = (hex = spec.borderHex): CellBorderSide => ({ style: 'medium', color: hex })

  const pushEmptyRow = (hpt = 10) => {
    rows.push(['', '', '', '', '', ''])
    rowHeights.push({ hpt })
  }

  // 1. HEADER SECTION (adapted per template)
  const bizContact = [
    business.rut ? `RUT: ${business.rut}` : '',
    business.giro,
    business.telefono,
    business.correo,
  ]
    .filter(Boolean)
    .join(' · ')

  const headerTextColor = spec.headerTextHex
  const headerSubColor = spec.headerSubtextHex
  const headerBg = spec.headerBgHex

  // Row 0: Business Name + Quote Title/Folio
  rows.push([m.businessName, '', '', `COTIZACIÓN N° ${quote.folio}`, '', ''])
  merges.push({ s: { r: 0, c: 0 }, e: { r: 0, c: 2 } }, { s: { r: 0, c: 3 }, e: { r: 0, c: 5 } })
  rowHeights.push({ hpt: 28 })
  reg.setRangeStyle(0, 0, 0, 2, {
    fontName: spec.fontFamily,
    fontSize: 14,
    bold: true,
    fontColor: headerTextColor,
    fillColor: headerBg,
    hAlign: quote.templateId === 'eventos' ? 'center' : 'left',
    borderTop: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
    borderLeft: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
  })
  reg.setRangeStyle(0, 3, 0, 5, {
    fontName: spec.fontFamily,
    fontSize: 13,
    bold: true,
    fontColor: quote.templateId === 'tecnico' ? 'FFFFFF' : headerTextColor,
    fillColor:
      quote.templateId === 'tecnico'
        ? spec.accentHex
        : quote.templateId === 'industrial'
          ? spec.cardBgHex
          : headerBg,
    hAlign: 'right',
    borderTop: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
    borderRight: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
  })

  // Row 1: Business Contact + Date
  rows.push([bizContact || spec.name, '', '', `Fecha: ${m.formattedDate}`, '', ''])
  merges.push({ s: { r: 1, c: 0 }, e: { r: 1, c: 2 } }, { s: { r: 1, c: 3 }, e: { r: 1, c: 5 } })
  rowHeights.push({ hpt: 20 })
  reg.setRangeStyle(1, 0, 1, 2, {
    fontName: spec.fontFamily,
    fontSize: 9.5,
    fontColor: headerSubColor,
    fillColor: headerBg,
    hAlign: quote.templateId === 'eventos' ? 'center' : 'left',
    wrapText: true,
    borderLeft: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
  })
  reg.setRangeStyle(1, 3, 1, 5, {
    fontName: spec.fontFamily,
    fontSize: 9.5,
    fontColor: quote.templateId === 'industrial' ? '475569' : headerSubColor,
    fillColor: quote.templateId === 'industrial' ? spec.cardBgHex : headerBg,
    hAlign: 'right',
  })

  // Row 2: Business Address + Validity
  const headerBottomBorder =
    quote.templateId === 'clasica' || quote.templateId === 'tecnico'
      ? medBorder(spec.accentHex)
      : quote.templateId === 'industrial'
        ? medBorder(spec.borderHex)
        : thinBorder(spec.borderHex)

  rows.push([business.direccion || '', '', '', `Validez: ${m.validityLabel} · ${spec.name}`, '', ''])
  merges.push({ s: { r: 2, c: 0 }, e: { r: 2, c: 2 } }, { s: { r: 2, c: 3 }, e: { r: 2, c: 5 } })
  rowHeights.push({ hpt: 20 })
  reg.setRangeStyle(2, 0, 2, 2, {
    fontName: spec.fontFamily,
    fontSize: 9,
    fontColor: headerSubColor,
    fillColor: headerBg,
    hAlign: quote.templateId === 'eventos' ? 'center' : 'left',
    borderBottom: headerBottomBorder,
    borderLeft: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
  })
  reg.setRangeStyle(2, 3, 2, 5, {
    fontName: spec.fontFamily,
    fontSize: 9,
    fontColor: quote.templateId === 'industrial' ? '475569' : headerSubColor,
    fillColor: quote.templateId === 'industrial' ? spec.cardBgHex : headerBg,
    hAlign: 'right',
    borderBottom: headerBottomBorder,
    borderRight: quote.templateId === 'industrial' ? medBorder(spec.borderHex) : undefined,
  })

  pushEmptyRow(8)

  // 2. CLIENT & TEMPLATE METADATA BLOCK
  const addSectionTitle = (title: string, bgHex: string, textHex: string, borderCol = spec.borderHex) => {
    const r = rows.length
    rows.push([title, '', '', '', '', ''])
    merges.push({ s: { r, c: 0 }, e: { r, c: 5 } })
    rowHeights.push({ hpt: 22 })
    reg.setRangeStyle(r, 0, r, 5, {
      fontName: spec.fontFamily,
      fontSize: 10,
      bold: true,
      fontColor: textHex,
      fillColor: bgHex,
      hAlign: 'left',
      borderTop: thinBorder(borderCol),
      borderBottom: thinBorder(borderCol),
      borderLeft: thinBorder(borderCol),
      borderRight: thinBorder(borderCol),
    })
  }

  const addTwoColumnCardRow = (
    leftText: string,
    rightText: string,
    boldLeft = false,
    bgHex = spec.cardBgHex,
    borderCol = spec.cardBorderHex,
    isFirst = false,
    isLast = false,
  ) => {
    const r = rows.length
    rows.push([leftText, '', '', rightText, '', ''])
    merges.push({ s: { r, c: 0 }, e: { r, c: 2 } }, { s: { r, c: 3 }, e: { r, c: 5 } })
    rowHeights.push({ hpt: Math.max(estimateRowHeight(leftText, 55, 19), estimateRowHeight(rightText, 48, 19)) })
    reg.setRangeStyle(r, 0, r, 2, {
      fontName: spec.fontFamily,
      fontSize: boldLeft ? 10.5 : 9.5,
      bold: boldLeft,
      fontColor: '0F172A',
      fillColor: bgHex,
      hAlign: 'left',
      wrapText: true,
      borderTop: isFirst ? thinBorder(borderCol) : undefined,
      borderBottom: isLast ? thinBorder(borderCol) : undefined,
      borderLeft: thinBorder(borderCol),
    })
    reg.setRangeStyle(r, 3, r, 5, {
      fontName: spec.fontFamily,
      fontSize: 9.5,
      fontColor: '334155',
      fillColor: bgHex,
      hAlign: 'left',
      wrapText: true,
      borderTop: isFirst ? thinBorder(borderCol) : undefined,
      borderBottom: isLast ? thinBorder(borderCol) : undefined,
      borderRight: thinBorder(borderCol),
    })
  }

  if (quote.templateId === 'industrial') {
    addSectionTitle('MANDANTE / CLIENTE Y CONDICIONES COMERCIALES', spec.cardBgHex, '334155', spec.borderHex)
    const r1 = rows.length
    rows.push([
      `Cliente: ${m.clientName}`,
      '',
      `N° Orden Compra: ${quote.extras.ordenCompra || 'Por emitir'}`,
      '',
      `Plazo Entrega: ${quote.extras.plazo || 'A convenir'}`,
      '',
    ])
    merges.push(
      { s: { r: r1, c: 0 }, e: { r: r1, c: 1 } },
      { s: { r: r1, c: 2 }, e: { r: r1, c: 3 } },
      { s: { r: r1, c: 4 }, e: { r: r1, c: 5 } },
    )
    rowHeights.push({ hpt: 22 })
    reg.setRangeStyle(r1, 0, r1, 1, {
      fontName: spec.fontFamily,
      fontSize: 10,
      bold: true,
      fillColor: 'FFFFFF',
      wrapText: true,
      borderTop: thinBorder(spec.borderHex),
      borderLeft: thinBorder(spec.borderHex),
      borderBottom: thinBorder('CBD5E1'),
      borderRight: thinBorder(spec.borderHex),
    })
    reg.setRangeStyle(r1, 2, r1, 3, {
      fontName: spec.fontFamily,
      fontSize: 9.5,
      fillColor: 'FFFFFF',
      wrapText: true,
      borderTop: thinBorder(spec.borderHex),
      borderBottom: thinBorder('CBD5E1'),
      borderRight: thinBorder('CBD5E1'),
    })
    reg.setRangeStyle(r1, 4, r1, 5, {
      fontName: spec.fontFamily,
      fontSize: 9.5,
      fillColor: 'FFFFFF',
      wrapText: true,
      borderTop: thinBorder(spec.borderHex),
      borderBottom: thinBorder('CBD5E1'),
      borderRight: thinBorder(spec.borderHex),
    })

    const r2 = rows.length
    rows.push([
      `RUT: ${quote.client.rut || '—'} · At.: ${quote.client.contacto || '—'} · Fono: ${quote.client.telefono || '—'}`,
      '',
      `Condiciones Pago: ${quote.extras.condicionesPago || 'Contado'}`,
      '',
      `Lugar / Faena: ${quote.extras.lugar || quote.client.direccion || 'Por definir'}`,
      '',
    ])
    merges.push(
      { s: { r: r2, c: 0 }, e: { r: r2, c: 1 } },
      { s: { r: r2, c: 2 }, e: { r: r2, c: 3 } },
      { s: { r: r2, c: 4 }, e: { r: r2, c: 5 } },
    )
    rowHeights.push({ hpt: 24 })
    reg.setRangeStyle(r2, 0, r2, 1, {
      fontName: spec.fontFamily,
      fontSize: 9,
      fontColor: '334155',
      fillColor: 'FFFFFF',
      wrapText: true,
      borderLeft: thinBorder(spec.borderHex),
      borderBottom: medBorder(spec.borderHex),
      borderRight: thinBorder(spec.borderHex),
    })
    reg.setRangeStyle(r2, 2, r2, 3, {
      fontName: spec.fontFamily,
      fontSize: 9.5,
      fillColor: 'FFFFFF',
      wrapText: true,
      borderBottom: medBorder(spec.borderHex),
      borderRight: thinBorder('CBD5E1'),
    })
    reg.setRangeStyle(r2, 4, r2, 5, {
      fontName: spec.fontFamily,
      fontSize: 9.5,
      fillColor: 'FFFFFF',
      wrapText: true,
      borderBottom: medBorder(spec.borderHex),
      borderRight: thinBorder(spec.borderHex),
    })
  } else if (quote.templateId === 'eventos') {
    addSectionTitle('PROPUESTA DE EVENTO / PACK', spec.cardBgHex, spec.accentHex, spec.cardBorderHex)
    addTwoColumnCardRow(
      `Cliente: ${m.clientName}`,
      `Contacto: ${quote.client.contacto || quote.client.telefono || quote.client.correo || '—'}`,
      true,
      'FFFFFF',
      spec.cardBorderHex,
      true,
      false,
    )
    addTwoColumnCardRow(
      `Fecha del Evento: ${m.formattedEventDate}`,
      `N° Personas / Invitados: ${quote.extras.numeroPersonas || 'Por confirmar'}`,
      false,
      spec.cardBgHex,
      spec.cardBorderHex,
      false,
      true,
    )
  } else {
    // Clásica, Minimalista, Técnico
    const clientTitle =
      quote.templateId === 'minimalista' ? 'PREPARADO PARA' : 'DATOS DEL CLIENTE Y CONTACTO'
    addSectionTitle(
      clientTitle,
      quote.templateId === 'minimalista' ? 'FFFFFF' : spec.cardBgHex,
      quote.templateId === 'tecnico' ? spec.accentHex : spec.accentSoftTextHex,
      spec.cardBorderHex,
    )
    addTwoColumnCardRow(
      `Cliente: ${m.clientName}`,
      `Atención: ${quote.client.contacto || '—'}`,
      true,
      spec.cardBgHex,
      spec.cardBorderHex,
      true,
      false,
    )
    addTwoColumnCardRow(
      `RUT: ${quote.client.rut || '—'}`,
      `Teléfono: ${quote.client.telefono || '—'}`,
      false,
      spec.cardBgHex,
      spec.cardBorderHex,
      false,
      false,
    )
    addTwoColumnCardRow(
      `Dirección: ${quote.client.direccion || '—'}`,
      `Correo: ${quote.client.correo || '—'}`,
      false,
      spec.cardBgHex,
      spec.cardBorderHex,
      false,
      true,
    )
  }

  pushEmptyRow(10)

  // 3. ITEMS TABLE(S)
  const itemRowIndices: number[] = []
  const laborRowIndices: number[] = []
  const partRowIndices: number[] = []
  let firstTableHeaderRow1Based: number | undefined

  const pushItemsBlock = (
    sectionTitle: string | null,
    sectionBg: string,
    sectionText: string,
    items: QuoteItem[],
    bucket: number[],
  ) => {
    if (sectionTitle) {
      addSectionTitle(`${sectionTitle} (${items.length} ítem(s))`, sectionBg, sectionText, spec.borderHex)
    }

    const hdrRow = rows.length
    if (!firstTableHeaderRow1Based) firstTableHeaderRow1Based = hdrRow + 1
    const descHeader =
      quote.templateId === 'eventos'
        ? 'Pack / Servicio'
        : quote.templateId === 'industrial'
          ? 'Descripción / Especificación'
          : 'Descripción'
    rows.push(['#', descHeader, 'Cant.', 'Unidad', 'Valor Unitario', 'Subtotal'])
    rowHeights.push({ hpt: 24 })

    const hAligns: ('left' | 'center' | 'right')[] = ['center', 'left', 'center', 'center', 'right', 'right']
    for (let c = 0; c < 6; c++) {
      reg.setCellStyle(hdrRow, c, {
        fontName: spec.fontFamily,
        fontSize: 9.5,
        bold: true,
        fontColor: spec.tableHeaderTextHex,
        fillColor: spec.tableHeaderBgHex,
        hAlign: hAligns[c],
        borderTop: thinBorder(spec.tableHeaderBorderHex),
        borderBottom: medBorder(spec.tableHeaderBorderHex),
        borderLeft: quote.templateId === 'minimalista' ? undefined : thinBorder(spec.borderHex),
        borderRight: quote.templateId === 'minimalista' ? undefined : thinBorder(spec.borderHex),
      })
    }

    if (items.length === 0) {
      const r = rows.length
      rows.push(['—', 'Sin ítems en esta sección', 0, 'un', 0, 0])
      rowHeights.push({ hpt: 22 })
      for (let c = 0; c < 6; c++) {
        reg.setCellStyle(r, c, {
          fontName: spec.fontFamily,
          fontSize: 9.5,
          italic: true,
          fontColor: '94A3B8',
          fillColor: spec.pageBgHex,
          hAlign: hAligns[c],
          numFmt: c >= 4 ? CLP_FMT : undefined,
          borderBottom: thinBorder(spec.rowBorderHex),
          borderLeft: quote.templateId === 'minimalista' ? undefined : thinBorder(spec.borderHex),
          borderRight: quote.templateId === 'minimalista' ? undefined : thinBorder(spec.borderHex),
        })
      }
      itemRowIndices.push(r)
      bucket.push(r)
      return
    }

    items.forEach((item, idx) => {
      const r = rows.length
      const desc = item.descripcion || 'Sin descripción'
      const sub = calculateItemTotal(item)
      rows.push([idx + 1, desc, item.cantidad, item.unidad || 'un', item.valorUnitario, sub])
      rowHeights.push({ hpt: estimateRowHeight(desc, 40, 21) })

      const rowBg = idx % 2 === 1 && quote.templateId === 'clasica' ? spec.zebraBgHex : spec.pageBgHex
      for (let c = 0; c < 6; c++) {
        reg.setCellStyle(r, c, {
          fontName: spec.fontFamily,
          fontSize: 9.5,
          bold: c === 5,
          fontColor: c === 1 && !item.descripcion ? '94A3B8' : '0F172A',
          fillColor: rowBg,
          hAlign: hAligns[c],
          wrapText: c === 1,
          numFmt: c >= 4 ? CLP_FMT : undefined,
          borderBottom: thinBorder(spec.rowBorderHex),
          borderLeft: quote.templateId === 'minimalista' || quote.templateId === 'eventos' ? undefined : thinBorder(spec.borderHex),
          borderRight: quote.templateId === 'minimalista' || quote.templateId === 'eventos' ? undefined : thinBorder(spec.borderHex),
        })
      }

      itemRowIndices.push(r)
      bucket.push(r)
    })
  }

  if (quote.templateId === 'tecnico') {
    pushItemsBlock('1. MANO DE OBRA / SERVICIO TÉCNICO', '334155', 'FFFFFF', m.laborItems, laborRowIndices)
    pushEmptyRow(8)
    pushItemsBlock('2. REPUESTOS / MATERIALES', 'FEF3C7', '92400E', m.partItems, partRowIndices)
  } else {
    pushItemsBlock(null, spec.tableHeaderBgHex, spec.tableHeaderTextHex, quote.items, laborRowIndices)
  }

  pushEmptyRow(10)

  // 4. TOTALS + SIDE NOTES / TEMPLATE SPECIFIC FOOTER
  const pushTotalLine = (
    leftLabel: string,
    leftValue: string,
    totLabel: string,
    totValue: number,
    options: {
      isTotalRow?: boolean
      isShadedEventos?: boolean
      leftBg?: string
      leftColor?: string
      leftBorder?: string
    } = {},
  ) => {
    const r = rows.length
    rows.push([leftLabel, leftValue, '', '', totLabel, totValue])
    merges.push({ s: { r, c: 1 }, e: { r, c: 3 } })
    rowHeights.push({ hpt: options.isTotalRow ? 24 : 20 })

    if (leftLabel || leftValue) {
      reg.setCellStyle(r, 0, {
        fontName: spec.fontFamily,
        fontSize: 9,
        bold: true,
        fontColor: options.leftColor ?? '334155',
        fillColor: options.leftBg ?? spec.pageBgHex,
        hAlign: 'left',
        wrapText: true,
        borderTop: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
        borderBottom: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
        borderLeft: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
      })
      reg.setRangeStyle(r, 1, r, 3, {
        fontName: spec.fontFamily,
        fontSize: 9,
        fontColor: options.leftColor ?? '334155',
        fillColor: options.leftBg ?? spec.pageBgHex,
        hAlign: 'left',
        wrapText: true,
        borderTop: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
        borderBottom: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
        borderRight: options.leftBorder ? thinBorder(options.leftBorder) : undefined,
      })
    }

    const totBg = options.isTotalRow
      ? spec.totalBgHex
      : options.isShadedEventos
        ? spec.accentSoftHex
        : 'FFFFFF'
    const totLblColor = options.isTotalRow
      ? spec.totalTextHex
      : options.isShadedEventos
        ? spec.accentHex
        : '475569'
    const totValColor = options.isTotalRow
      ? spec.totalValueHex
      : options.isShadedEventos
        ? spec.accentHex
        : '0F172A'

    reg.setCellStyle(r, 4, {
      fontName: spec.fontFamily,
      fontSize: options.isTotalRow ? 10.5 : 9.5,
      bold: Boolean(options.isTotalRow || options.isShadedEventos),
      fontColor: totLblColor,
      fillColor: totBg,
      hAlign: 'left',
      borderTop: thinBorder(spec.borderHex),
      borderBottom: options.isTotalRow ? medBorder(spec.borderHex) : thinBorder(spec.borderHex),
      borderLeft: thinBorder(spec.borderHex),
    })
    reg.setCellStyle(r, 5, {
      fontName: spec.fontFamily,
      fontSize: options.isTotalRow ? 11 : 9.5,
      bold: true,
      fontColor: totValColor,
      fillColor: totBg,
      hAlign: 'right',
      numFmt: CLP_FMT,
      borderTop: thinBorder(spec.borderHex),
      borderBottom: options.isTotalRow ? medBorder(spec.borderHex) : thinBorder(spec.borderHex),
      borderRight: thinBorder(spec.borderHex),
    })

    return r
  }

  // Left side notes queued alongside totals
  const leftNotes: { label: string; value: string; bg?: string; color?: string; border?: string }[] = []
  if (quote.templateId === 'tecnico') {
    leftNotes.push({
      label: 'Garantía:',
      value: quote.extras.garantia || '90 días por mano de obra',
      bg: 'FFFBEB',
      color: 'B45309',
      border: 'FDE68A',
    })
    const techObs = [quote.extras.observacionesTecnicas, quote.observaciones].filter((s) => s.trim()).join(' · ')
    if (techObs) {
      leftNotes.push({ label: 'Obs. técnicas:', value: techObs, bg: 'F8FAFC', color: '334155', border: 'CBD5E1' })
    }
  } else if (quote.observaciones.trim()) {
    leftNotes.push({
      label: quote.templateId === 'eventos' ? 'Detalles:' : 'Observaciones:',
      value: quote.observaciones,
      bg: spec.cardBgHex,
      color: '334155',
      border: spec.cardBorderHex,
    })
  }
  if (m.hasBank) {
    leftNotes.push({
      label: 'Transferencia:',
      value: `${m.bankLine}${business.rut ? ` · RUT ${business.rut}` : ''}`,
      bg: quote.templateId === 'eventos' ? 'F3EDE4' : spec.cardBgHex,
      color: spec.accentSoftTextHex,
      border: spec.cardBorderHex,
    })
  }

  const n0 = leftNotes[0]
  const netoRow = pushTotalLine(
    n0?.label ?? '',
    n0?.value ?? '',
    quote.templateId === 'industrial' ? 'SUBTOTAL NETO' : 'Subtotal Neto',
    m.totals.neto,
    { leftBg: n0?.bg, leftColor: n0?.color, leftBorder: n0?.border },
  )

  let ivaRow = -1
  let nextNoteIdx = 1
  if (quote.incluirIva) {
    const nIva = leftNotes[nextNoteIdx]
    nextNoteIdx++
    ivaRow = pushTotalLine(nIva?.label ?? '', nIva?.value ?? '', 'IVA (19%)', m.totals.iva, {
      leftBg: nIva?.bg,
      leftColor: nIva?.color,
      leftBorder: nIva?.border,
    })
  }

  const nTot = leftNotes[nextNoteIdx]
  nextNoteIdx++
  const totalLabel =
    quote.templateId === 'industrial'
      ? 'TOTAL GENERAL'
      : quote.templateId === 'eventos'
        ? 'Total Propuesta'
        : 'TOTAL'

  const totalRow = pushTotalLine(nTot?.label ?? '', nTot?.value ?? '', totalLabel, m.totals.total, {
    isTotalRow: true,
    leftBg: nTot?.bg,
    leftColor: nTot?.color,
    leftBorder: nTot?.border,
  })

  let abonoRow = -1
  let saldoRow = -1
  if (quote.templateId === 'eventos') {
    const nAb = leftNotes[nextNoteIdx]
    nextNoteIdx++
    abonoRow = pushTotalLine(
      nAb?.label ?? '',
      nAb?.value ?? '',
      `Abono reserva (${m.abonoPct}%)`,
      m.abonoMonto,
      { isShadedEventos: true, leftBg: nAb?.bg, leftColor: nAb?.color, leftBorder: nAb?.border },
    )
    saldoRow = pushTotalLine('', '', `Saldo (${100 - m.abonoPct}%)`, m.saldoMonto)
  }

  // Remaining left notes if any
  for (let i = nextNoteIdx; i < leftNotes.length; i++) {
    const note = leftNotes[i]
    const r = rows.length
    rows.push([note.label, note.value, '', '', '', ''])
    merges.push({ s: { r, c: 1 }, e: { r, c: 5 } })
    rowHeights.push({ hpt: estimateRowHeight(note.value, 80, 20) })
    reg.setCellStyle(r, 0, {
      fontName: spec.fontFamily,
      fontSize: 9,
      bold: true,
      fontColor: note.color ?? '334155',
      fillColor: note.bg ?? spec.pageBgHex,
      borderTop: note.border ? thinBorder(note.border) : undefined,
      borderBottom: note.border ? thinBorder(note.border) : undefined,
      borderLeft: note.border ? thinBorder(note.border) : undefined,
    })
    reg.setRangeStyle(r, 1, r, 5, {
      fontName: spec.fontFamily,
      fontSize: 9,
      fontColor: note.color ?? '334155',
      fillColor: note.bg ?? spec.pageBgHex,
      wrapText: true,
      borderTop: note.border ? thinBorder(note.border) : undefined,
      borderBottom: note.border ? thinBorder(note.border) : undefined,
      borderRight: note.border ? thinBorder(note.border) : undefined,
    })
  }

  // Industrial Double Signature Row
  if (quote.templateId === 'industrial') {
    pushEmptyRow(26)
    const sigRow = rows.length
    rows.push([
      `Emitido por: ${m.businessName}`,
      '',
      '',
      'Aceptación Cliente (Nombre / Firma / Timbre)',
      '',
      '',
    ])
    merges.push({ s: { r: sigRow, c: 0 }, e: { r: sigRow, c: 2 } }, { s: { r: sigRow, c: 3 }, e: { r: sigRow, c: 5 } })
    rowHeights.push({ hpt: 22 })
    reg.setRangeStyle(sigRow, 0, sigRow, 2, {
      fontName: spec.fontFamily,
      fontSize: 9,
      bold: true,
      hAlign: 'center',
      borderTop: thinBorder(spec.borderHex),
    })
    reg.setRangeStyle(sigRow, 3, sigRow, 5, {
      fontName: spec.fontFamily,
      fontSize: 9,
      bold: true,
      hAlign: 'center',
      borderTop: thinBorder(spec.borderHex),
    })
  }

  const ws = XLSX.utils.aoa_to_sheet(rows)
  ws['!merges'] = merges
  ws['!rows'] = rowHeights
  ws['!cols'] = [
    { wch: 15 }, // A: # / labels
    { wch: 42 }, // B: Descripción
    { wch: 11 }, // C: Cantidad
    { wch: 12 }, // D: Unidad
    { wch: 19 }, // E: Valor Unitario
    { wch: 20 }, // F: Subtotal
  ]

  // Apply dynamic Excel formulas
  itemRowIndices.forEach((r) => {
    const qtyRef = XLSX.utils.encode_cell({ r, c: 2 })
    const unitRef = XLSX.utils.encode_cell({ r, c: 4 })
    const subCell = ws[XLSX.utils.encode_cell({ r, c: 5 })]
    const subVal = typeof subCell?.v === 'number' ? subCell.v : 0
    setFormulaCell(ws, r, 5, `ROUND(${qtyRef}*${unitRef},0)`, subVal)
  })

  if (itemRowIndices.length > 0) {
    const sumRefs = itemRowIndices.map((r) => XLSX.utils.encode_cell({ r, c: 5 })).join('+')
    setFormulaCell(ws, netoRow, 5, sumRefs, m.totals.neto)
  }

  const netoRef = XLSX.utils.encode_cell({ r: netoRow, c: 5 })
  if (ivaRow >= 0) {
    setFormulaCell(ws, ivaRow, 5, `ROUND(${netoRef}*0.19,0)`, m.totals.iva)
    const ivaRef = XLSX.utils.encode_cell({ r: ivaRow, c: 5 })
    setFormulaCell(ws, totalRow, 5, `${netoRef}+${ivaRef}`, m.totals.total)
  } else {
    setFormulaCell(ws, totalRow, 5, netoRef, m.totals.total)
  }

  if (abonoRow >= 0 && saldoRow >= 0) {
    const totalRef = XLSX.utils.encode_cell({ r: totalRow, c: 5 })
    const abonoRef = XLSX.utils.encode_cell({ r: abonoRow, c: 5 })
    setFormulaCell(ws, abonoRow, 5, `ROUND(${totalRef}*${m.abonoPct / 100},0)`, m.abonoMonto)
    setFormulaCell(ws, saldoRow, 5, `${totalRef}-${abonoRef}`, m.saldoMonto)
  }

  const sheetName = `Cotizacion_${quote.folio}`
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, sheetName)

  const styledBytes = applyStylesAndA4PrintSetup(wb, reg, {
    sheetName,
    lastRowIndex: rows.length - 1,
    lastColIndex: 5,
    repeatHeaderRow1Based: firstTableHeaderRow1Based,
    orientation: 'portrait',
  })

  const blob = new Blob([styledBytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  saveAs(blob, `Cotizacion_${quote.folio}${clientSlug}.xlsx`)
}
