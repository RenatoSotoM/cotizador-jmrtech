import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx'
import { saveAs } from 'file-saver'
import type { BusinessConfig, QuoteData } from '../../types/quote'
import { TEMPLATES_META } from '../../types/quote'
import {
  calculateItemTotal,
  calculateTotals,
  formatCLP,
  formatDateCL,
  sanitizeFileName,
} from '../formatters'

const CELL_MARGINS = { top: 100, bottom: 100, left: 140, right: 140 }

function base64ToUint8Array(dataUrl: string): { bytes: Uint8Array; type: 'png' | 'jpg' } | null {
  try {
    const [header, data] = dataUrl.split(',')
    if (!data) return null
    const binary = atob(data)
    const bytes = new Uint8Array(binary.length)
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i)
    }
    const type = header.includes('image/jpeg') || header.includes('image/jpg') ? 'jpg' : 'png'
    return { bytes, type }
  } catch {
    return null
  }
}

export async function exportQuoteToWord(quote: QuoteData, business: BusinessConfig): Promise<void> {
  const totals = calculateTotals(quote.items, quote.incluirIva)
  const meta = TEMPLATES_META.find((t) => t.id === quote.templateId)
  const accentHex = (meta?.accentHex ?? '#1e3a8a').replace('#', '')

  const headerChildren: Paragraph[] = []

  if (business.logoBase64) {
    const decoded = base64ToUint8Array(business.logoBase64)
    if (decoded) {
      headerChildren.push(
        new Paragraph({
          children: [
            new ImageRun({
              data: decoded.bytes,
              type: decoded.type,
              transformation: { width: 64, height: 64 },
            }),
          ],
          spacing: { after: 100 },
        }),
      )
    }
  }

  headerChildren.push(
    new Paragraph({
      children: [
        new TextRun({
          text: business.nombre || 'Tu Negocio / Empresa',
          bold: true,
          size: 32,
          color: accentHex,
        }),
      ],
      spacing: { after: 60 },
    }),
  )

  const bizDetails = [
    business.rut ? `RUT: ${business.rut}` : '',
    business.giro,
    business.telefono,
    business.correo,
    business.direccion,
  ]
    .filter(Boolean)
    .join(' · ')

  if (bizDetails) {
    headerChildren.push(
      new Paragraph({
        children: [new TextRun({ text: bizDetails, size: 19, color: '475569' })],
        spacing: { after: 140 },
      }),
    )
  }

  const headerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
      bottom: { style: BorderStyle.SINGLE, size: 12, color: accentHex },
      left: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
      right: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 62, type: WidthType.PERCENTAGE },
            margins: { top: 40, bottom: 120, left: 0, right: 100 },
            children: headerChildren,
          }),
          new TableCell({
            width: { size: 38, type: WidthType.PERCENTAGE },
            margins: { top: 40, bottom: 120, left: 100, right: 0 },
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({
                    text: `COTIZACIÓN N° ${quote.folio}`,
                    bold: true,
                    size: 28,
                    color: accentHex,
                  }),
                ],
              }),
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: `Fecha: ${formatDateCL(quote.fecha)}`, size: 20, color: '334155' })],
              }),
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({ text: `Validez: ${quote.validez || '15 días'}`, size: 20, color: '64748b' }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  })

  const clientDetails = [
    quote.client.rut ? `RUT: ${quote.client.rut}` : '',
    quote.client.contacto ? `Atención: ${quote.client.contacto}` : '',
    quote.client.telefono ? `Fono: ${quote.client.telefono}` : '',
    quote.client.correo ? `Correo: ${quote.client.correo}` : '',
    quote.client.direccion ? `Dirección: ${quote.client.direccion}` : '',
  ]
    .filter(Boolean)
    .join(' · ')

  const clientBlock = new Paragraph({
    spacing: { before: 220, after: 120 },
    children: [
      new TextRun({ text: 'CLIENTE: ', bold: true, size: 21, color: accentHex }),
      new TextRun({ text: quote.client.nombre || 'Cliente por definir', bold: true, size: 22 }),
      ...(clientDetails
        ? [new TextRun({ text: clientDetails, size: 19, color: '475569', break: 1 })]
        : []),
    ],
  })

  const templateDetailsParagraphs: Paragraph[] = []
  if (quote.templateId === 'eventos') {
    templateDetailsParagraphs.push(
      new Paragraph({
        spacing: { after: 160 },
        children: [
          new TextRun({ text: 'Fecha del evento: ', bold: true, size: 20, color: accentHex }),
          new TextRun({
            text: quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
            size: 20,
          }),
          new TextRun({ text: '   ·   N° Personas: ', bold: true, size: 20, color: accentHex }),
          new TextRun({ text: quote.extras.numeroPersonas || 'Por confirmar', size: 20 }),
        ],
      }),
    )
  } else if (quote.templateId === 'industrial') {
    templateDetailsParagraphs.push(
      new Paragraph({
        spacing: { after: 160 },
        children: [
          new TextRun({ text: 'OC: ', bold: true, size: 19, color: accentHex }),
          new TextRun({ text: `${quote.extras.ordenCompra || 'Por emitir'}  ·  `, size: 19 }),
          new TextRun({ text: 'Plazo: ', bold: true, size: 19, color: accentHex }),
          new TextRun({ text: `${quote.extras.plazo || 'A convenir'}  ·  `, size: 19 }),
          new TextRun({ text: 'Pago: ', bold: true, size: 19, color: accentHex }),
          new TextRun({ text: quote.extras.condicionesPago || 'Contado', size: 19 }),
        ],
      }),
    )
  } else if (quote.templateId === 'tecnico') {
    templateDetailsParagraphs.push(
      new Paragraph({
        spacing: { after: 160 },
        children: [
          new TextRun({ text: 'Garantía: ', bold: true, size: 20, color: accentHex }),
          new TextRun({ text: quote.extras.garantia || '90 días por mano de obra', size: 20 }),
        ],
      }),
    )
  }

  const itemHeaderRow = new TableRow({
    tableHeader: true,
    children: ['Descripción', 'Cant.', 'Unidad', 'V. Unitario', 'Subtotal'].map(
      (label, idx) =>
        new TableCell({
          margins: CELL_MARGINS,
          shading: { type: ShadingType.SOLID, color: accentHex },
          children: [
            new Paragraph({
              alignment: idx >= 3 ? AlignmentType.RIGHT : idx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
              children: [new TextRun({ text: label, bold: true, color: 'ffffff', size: 20 })],
            }),
          ],
        }),
    ),
  })

  const itemRows = quote.items.map(
    (item) =>
      new TableRow({
        children: [
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                children: [
                  new TextRun({
                    text:
                      quote.templateId === 'tecnico'
                        ? `[${item.categoria === 'repuestos' ? 'Repuesto' : 'Mano de obra'}] ${item.descripcion || 'Sin descripción'}`
                        : item.descripcion || 'Sin descripción',
                    size: 20,
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: String(item.cantidad), size: 20 })],
              }),
            ],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: item.unidad || 'un', size: 20 })],
              }),
            ],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 20 })],
              }),
            ],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 20 })],
              }),
            ],
          }),
        ],
      }),
  )

  const itemsTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [itemHeaderRow, ...itemRows],
  })

  const totalsParagraphs: Paragraph[] = [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 200 },
      children: [new TextRun({ text: `Subtotal Neto: ${formatCLP(totals.neto)}`, size: 21 })],
    }),
  ]

  if (quote.incluirIva) {
    totalsParagraphs.push(
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: `IVA (19%): ${formatCLP(totals.iva)}`, size: 21 })],
      }),
    )
  }

  totalsParagraphs.push(
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { before: 60, after: 180 },
      children: [
        new TextRun({
          text: `TOTAL: ${formatCLP(totals.total)}`,
          bold: true,
          size: 28,
          color: accentHex,
        }),
      ],
    }),
  )

  if (quote.templateId === 'eventos') {
    const pct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
    const abono = Math.round((totals.total * pct) / 100)
    totalsParagraphs.push(
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        children: [
          new TextRun({
            text: `Abono reserva (${pct}%): ${formatCLP(abono)} · Saldo: ${formatCLP(totals.total - abono)}`,
            size: 20,
            color: '475569',
          }),
        ],
      }),
    )
  }

  const extraParagraphs: Paragraph[] = []
  if (quote.observaciones.trim()) {
    extraParagraphs.push(
      new Paragraph({
        spacing: { before: 140 },
        children: [
          new TextRun({ text: 'Observaciones: ', bold: true, size: 20 }),
          new TextRun({ text: quote.observaciones, size: 20, color: '334155' }),
        ],
      }),
    )
  }

  if (business.banco || business.numeroCuenta) {
    extraParagraphs.push(
      new Paragraph({
        spacing: { before: 120 },
        children: [
          new TextRun({ text: 'Datos para transferencia: ', bold: true, size: 20, color: accentHex }),
          new TextRun({
            text: [business.banco, business.tipoCuenta, business.numeroCuenta ? `N° ${business.numeroCuenta}` : '']
              .filter(Boolean)
              .join(' · '),
            size: 20,
          }),
        ],
      }),
    )
  }

  const doc = new Document({
    sections: [
      {
        children: [
          headerTable,
          clientBlock,
          ...templateDetailsParagraphs,
          itemsTable,
          ...totalsParagraphs,
          ...extraParagraphs,
        ],
      },
    ],
  })

  const blob = await Packer.toBlob(doc)
  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  saveAs(blob, `Cotizacion_${quote.folio}${clientSlug}.docx`)
}
