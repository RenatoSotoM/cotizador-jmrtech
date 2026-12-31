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
import type { BusinessConfig, QuoteData, QuoteItem, QuoteTotals } from '../../types/quote'
import {
  calculateItemTotal,
  calculateTotals,
  formatCLP,
  formatDateCL,
  sanitizeFileName,
} from '../formatters'

const CELL_MARGINS = { top: 90, bottom: 90, left: 130, right: 130 }
const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
  left: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
  right: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
}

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

function buildLogoParagraph(logoBase64: string | null, align: (typeof AlignmentType)[keyof typeof AlignmentType] = AlignmentType.LEFT) {
  if (!logoBase64) return null
  const decoded = base64ToUint8Array(logoBase64)
  if (!decoded) return null
  return new Paragraph({
    alignment: align,
    spacing: { after: 80 },
    children: [
      new ImageRun({
        data: decoded.bytes,
        type: decoded.type,
        transformation: { width: 58, height: 58 },
      }),
    ],
  })
}

function buildItemsTable(
  items: QuoteItem[],
  headerBgHex: string,
  headerTextHex = 'ffffff',
  borderHex = 'cbd5e1',
  includeIndex = false,
) {
  const headers = includeIndex
    ? ['#', 'Descripción', 'Cant.', 'Unidad', 'V. Unitario', 'Subtotal']
    : ['Descripción', 'Cant.', 'Unidad', 'V. Unitario', 'Subtotal']

  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((label, idx) => {
      const isRight = idx >= headers.length - 2
      const isLeft = includeIndex ? idx === 1 : idx === 0
      return new TableCell({
        margins: CELL_MARGINS,
        shading: { type: ShadingType.SOLID, color: headerBgHex },
        children: [
          new Paragraph({
            alignment: isRight ? AlignmentType.RIGHT : isLeft ? AlignmentType.LEFT : AlignmentType.CENTER,
            children: [new TextRun({ text: label, bold: true, color: headerTextHex, size: 19 })],
          }),
        ],
      })
    }),
  })

  const dataRows =
    items.length === 0
      ? [
          new TableRow({
            children: [
              new TableCell({
                columnSpan: headers.length,
                margins: CELL_MARGINS,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: 'Sin ítems en esta sección', italics: true, color: '94a3b8', size: 19 })],
                  }),
                ],
              }),
            ],
          }),
        ]
      : items.map((item, idx) => {
          const cells = [
            ...(includeIndex
              ? [
                  new TableCell({
                    margins: CELL_MARGINS,
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: String(idx + 1), size: 19, color: '64748b' })],
                      }),
                    ],
                  }),
                ]
              : []),
            new TableCell({
              margins: CELL_MARGINS,
              children: [
                new Paragraph({
                  children: [new TextRun({ text: item.descripcion || 'Sin descripción', size: 19, color: '0f172a' })],
                }),
              ],
            }),
            new TableCell({
              margins: CELL_MARGINS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: String(item.cantidad), size: 19 })],
                }),
              ],
            }),
            new TableCell({
              margins: CELL_MARGINS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: item.unidad || 'un', size: 19, color: '64748b' })],
                }),
              ],
            }),
            new TableCell({
              margins: CELL_MARGINS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 19 })],
                }),
              ],
            }),
            new TableCell({
              margins: CELL_MARGINS,
              children: [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 19 })],
                }),
              ],
            }),
          ]
          return new TableRow({ children: cells })
        })

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 6, color: borderHex },
      bottom: { style: BorderStyle.SINGLE, size: 6, color: borderHex },
      left: { style: BorderStyle.SINGLE, size: 4, color: borderHex },
      right: { style: BorderStyle.SINGLE, size: 4, color: borderHex },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      insideVertical: { style: BorderStyle.SINGLE, size: 4, color: borderHex },
    },
    rows: [headerRow, ...dataRows],
  })
}

function buildTotalsBox(
  totals: QuoteTotals,
  incluirIva: boolean,
  accentHex: string,
  extraRows: { label: string; value: string; shaded?: boolean }[] = [],
) {
  const rows: TableRow[] = [
    new TableRow({
      children: [
        new TableCell({
          margins: CELL_MARGINS,
          children: [new Paragraph({ children: [new TextRun({ text: 'Subtotal Neto', size: 19, color: '475569' })] })],
        }),
        new TableCell({
          margins: CELL_MARGINS,
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: formatCLP(totals.neto), bold: true, size: 19 })],
            }),
          ],
        }),
      ],
    }),
  ]

  if (incluirIva) {
    rows.push(
      new TableRow({
        children: [
          new TableCell({
            margins: CELL_MARGINS,
            children: [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 19, color: '475569' })] })],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(totals.iva), bold: true, size: 19 })],
              }),
            ],
          }),
        ],
      }),
    )
  }

  rows.push(
    new TableRow({
      children: [
        new TableCell({
          margins: CELL_MARGINS,
          shading: { type: ShadingType.SOLID, color: accentHex },
          children: [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, color: 'ffffff', size: 22 })] })],
        }),
        new TableCell({
          margins: CELL_MARGINS,
          shading: { type: ShadingType.SOLID, color: accentHex },
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: formatCLP(totals.total), bold: true, color: 'ffffff', size: 22 })],
            }),
          ],
        }),
      ],
    }),
  )

  extraRows.forEach((er) => {
    rows.push(
      new TableRow({
        children: [
          new TableCell({
            margins: CELL_MARGINS,
            ...(er.shaded ? { shading: { type: ShadingType.SOLID, color: 'f3ede4' } } : {}),
            children: [new Paragraph({ children: [new TextRun({ text: er.label, bold: er.shaded, size: 18, color: '433022' })] })],
          }),
          new TableCell({
            margins: CELL_MARGINS,
            ...(er.shaded ? { shading: { type: ShadingType.SOLID, color: 'f3ede4' } } : {}),
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: er.value, bold: er.shaded, size: 18, color: '433022' })],
              }),
            ],
          }),
        ],
      }),
    )
  })

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 6, color: accentHex },
      bottom: { style: BorderStyle.SINGLE, size: 6, color: accentHex },
      left: { style: BorderStyle.SINGLE, size: 6, color: accentHex },
      right: { style: BorderStyle.SINGLE, size: 6, color: accentHex },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
    },
    rows,
  })
}

function buildBottomSplit(
  leftChildren: Paragraph[],
  totalsTable: Table,
) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 56, type: WidthType.PERCENTAGE },
            margins: { top: 0, bottom: 0, left: 0, right: 200 },
            children: leftChildren.length > 0 ? leftChildren : [new Paragraph({ text: '' })],
          }),
          new TableCell({
            width: { size: 44, type: WidthType.PERCENTAGE },
            children: [totalsTable],
          }),
        ],
      }),
    ],
  })
}

function getBankParagraph(business: BusinessConfig, accentHex: string) {
  if (!business.banco && !business.numeroCuenta) return null
  const text = [
    business.banco,
    business.tipoCuenta,
    business.numeroCuenta ? `N° ${business.numeroCuenta}` : '',
    business.rut ? `RUT ${business.rut}` : '',
  ]
    .filter(Boolean)
    .join(' · ')
  return new Paragraph({
    spacing: { before: 120 },
    children: [
      new TextRun({ text: 'Datos para transferencia: ', bold: true, size: 19, color: accentHex }),
      new TextRun({ text, size: 19, color: '334155' }),
    ],
  })
}

function buildBannerHeader(
  business: BusinessConfig,
  quote: QuoteData,
  bgHex: string,
  subtitleText?: string,
) {
  const logo = buildLogoParagraph(business.logoBase64)
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 62, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgHex },
            margins: { top: 180, bottom: 180, left: 200, right: 120 },
            children: [
              ...(logo ? [logo] : []),
              new Paragraph({
                children: [
                  new TextRun({
                    text: business.nombre || 'Tu Negocio / Empresa',
                    bold: true,
                    size: 28,
                    color: 'ffffff',
                  }),
                ],
              }),
              ...(business.giro || subtitleText
                ? [
                    new Paragraph({
                      children: [
                        new TextRun({ text: business.giro || subtitleText || '', size: 18, color: 'dbeafe' }),
                      ],
                    }),
                  ]
                : []),
              new Paragraph({
                spacing: { before: 40 },
                children: [
                  new TextRun({
                    text: [business.rut ? `RUT ${business.rut}` : '', business.telefono, business.correo]
                      .filter(Boolean)
                      .join(' · '),
                    size: 17,
                    color: 'e2e8f0',
                  }),
                ],
              }),
            ],
          }),
          new TableCell({
            width: { size: 38, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgHex },
            margins: { top: 180, bottom: 180, left: 120, right: 200 },
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: 'COTIZACIÓN', size: 17, color: 'cbd5e1', bold: true })],
              }),
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: `N° ${quote.folio}`, bold: true, size: 32, color: 'ffffff' })],
              }),
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                spacing: { before: 40 },
                children: [
                  new TextRun({ text: `Fecha: ${formatDateCL(quote.fecha)}`, size: 18, color: 'e2e8f0' }),
                ],
              }),
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  new TextRun({ text: `Validez: ${quote.validez || '15 días'}`, size: 18, color: 'e2e8f0' }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  })
}

function buildClientCard(quote: QuoteData, accentHex: string, bgHex = 'f8fafc') {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      left: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      right: { style: BorderStyle.SINGLE, size: 4, color: 'e2e8f0' },
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 55, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgHex },
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                children: [new TextRun({ text: 'CLIENTE', bold: true, size: 17, color: accentHex })],
              }),
              new Paragraph({
                spacing: { before: 40 },
                children: [
                  new TextRun({ text: quote.client.nombre || 'Cliente por definir', bold: true, size: 22 }),
                ],
              }),
              ...(quote.client.rut
                ? [new Paragraph({ children: [new TextRun({ text: `RUT: ${quote.client.rut}`, size: 18, color: '475569' })] })]
                : []),
              ...(quote.client.direccion
                ? [new Paragraph({ children: [new TextRun({ text: quote.client.direccion, size: 18, color: '475569' })] })]
                : []),
            ],
          }),
          new TableCell({
            width: { size: 45, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgHex },
            margins: CELL_MARGINS,
            children: [
              new Paragraph({
                children: [new TextRun({ text: 'CONTACTO', bold: true, size: 17, color: accentHex })],
              }),
              new Paragraph({
                spacing: { before: 40 },
                children: [new TextRun({ text: `Atención: ${quote.client.contacto || '—'}`, size: 18, color: '334155' })],
              }),
              new Paragraph({
                children: [new TextRun({ text: `Teléfono: ${quote.client.telefono || '—'}`, size: 18, color: '334155' })],
              }),
              new Paragraph({
                children: [new TextRun({ text: `Correo: ${quote.client.correo || '—'}`, size: 18, color: '334155' })],
              }),
            ],
          }),
        ],
      }),
    ],
  })
}

export async function exportQuoteToWord(quote: QuoteData, business: BusinessConfig): Promise<void> {
  const totals = calculateTotals(quote.items, quote.incluirIva)
  const children: (Paragraph | Table)[] = []

  if (quote.templateId === 'eventos') {
    const earth = '7c5c43'
    const darkEarth = '433022'
    const logo = buildLogoParagraph(business.logoBase64, AlignmentType.CENTER)
    if (logo) children.push(logo)

    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: business.nombre || 'Tu Negocio / Empresa', bold: true, size: 32, color: darkEarth })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 140 },
        children: [
          new TextRun({
            text: [business.giro, business.telefono, business.correo].filter(Boolean).join(' · ') || 'Eventos & Packs',
            size: 18,
            color: earth,
          }),
        ],
      }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          ...NO_BORDERS,
          top: { style: BorderStyle.SINGLE, size: 6, color: 'd6cbbd' },
        },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: 60, type: WidthType.PERCENTAGE },
                margins: { top: 140, bottom: 120, left: 0, right: 80 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: 'PROPUESTA DE EVENTO / PACK', bold: true, size: 17, color: earth })],
                  }),
                  new Paragraph({
                    children: [new TextRun({ text: quote.client.nombre || 'Cliente por definir', bold: true, size: 26, color: darkEarth })],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 40, type: WidthType.PERCENTAGE },
                margins: { top: 140, bottom: 120, left: 80, right: 0 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: `Cotización N° ${quote.folio}`, bold: true, size: 22, color: earth })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: `Emitida el ${formatDateCL(quote.fecha)}`, size: 18, color: '78685a' })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: `Validez: ${quote.validez || '15 días'}`, size: 18, color: '78685a' })],
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 4, color: 'e2d7c8' },
          bottom: { style: BorderStyle.SINGLE, size: 4, color: 'e2d7c8' },
          left: { style: BorderStyle.SINGLE, size: 4, color: 'e2d7c8' },
          right: { style: BorderStyle.SINGLE, size: 4, color: 'e2d7c8' },
          insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
          insideVertical: { style: BorderStyle.NONE, size: 0, color: 'ffffff' },
        },
        rows: [
          new TableRow({
            children: [
              {
                label: 'FECHA DEL EVENTO',
                val: quote.extras.fechaEvento ? formatDateCL(quote.extras.fechaEvento) : 'Por confirmar',
              },
              { label: 'N° PERSONAS', val: quote.extras.numeroPersonas || 'Por confirmar' },
              { label: 'CONTACTO CLIENTE', val: quote.client.telefono || quote.client.correo || '—' },
            ].map(
              (box) =>
                new TableCell({
                  width: { size: 33, type: WidthType.PERCENTAGE },
                  shading: { type: ShadingType.SOLID, color: 'f3ede4' },
                  margins: CELL_MARGINS,
                  children: [
                    new Paragraph({ children: [new TextRun({ text: box.label, size: 16, bold: true, color: earth })] }),
                    new Paragraph({ children: [new TextRun({ text: box.val, size: 20, bold: true, color: darkEarth })] }),
                  ],
                }),
            ),
          }),
        ],
      }),
      new Paragraph({ text: '', spacing: { after: 140 } }),
      buildItemsTable(quote.items, earth, 'ffffff', 'd6cbbd', false),
      new Paragraph({ text: '', spacing: { after: 160 } }),
    )

    const pct = Math.min(100, Math.max(0, quote.extras.porcentajeAbono || 50))
    const abono = Math.round((totals.total * pct) / 100)
    const leftNotes: Paragraph[] = []
    if (quote.observaciones.trim()) {
      leftNotes.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Detalles incluidos: ', bold: true, size: 19, color: earth }),
            new TextRun({ text: quote.observaciones, size: 19, color: '5c4b3c' }),
          ],
        }),
      )
    }
    const bankP = getBankParagraph(business, earth)
    if (bankP) leftNotes.push(bankP)

    children.push(
      buildBottomSplit(
        leftNotes,
        buildTotalsBox(totals, quote.incluirIva, earth, [
          { label: `Abono reserva (${pct}%)`, value: formatCLP(abono), shaded: true },
          { label: `Saldo (${100 - pct}%)`, value: formatCLP(totals.total - abono) },
        ]),
      ),
    )
  } else if (quote.templateId === 'tecnico') {
    const graphite = '334155'
    const amber = 'd97706'
    const labor = quote.items.filter((i) => i.categoria !== 'repuestos')
    const parts = quote.items.filter((i) => i.categoria === 'repuestos')

    children.push(
      buildBannerHeader(business, quote, graphite, 'Servicios Técnicos y Mantención'),
      new Paragraph({ text: '', spacing: { after: 140 } }),
      buildClientCard(quote, amber),
      new Paragraph({
        spacing: { before: 180, after: 80 },
        children: [new TextRun({ text: '1. MANO DE OBRA / SERVICIO TÉCNICO', bold: true, size: 20, color: graphite })],
      }),
      buildItemsTable(labor, graphite, 'ffffff', 'cbd5e1', false),
      new Paragraph({
        spacing: { before: 180, after: 80 },
        children: [new TextRun({ text: '2. REPUESTOS / MATERIALES', bold: true, size: 20, color: '92400e' })],
      }),
      buildItemsTable(parts, 'fef3c7', '92400e', 'cbd5e1', false),
      new Paragraph({ text: '', spacing: { after: 160 } }),
    )

    const leftNotes: Paragraph[] = [
      new Paragraph({
        children: [
          new TextRun({ text: 'Garantía del servicio: ', bold: true, size: 19, color: 'b45309' }),
          new TextRun({ text: quote.extras.garantia || '90 días por mano de obra', size: 19, color: '78350f' }),
        ],
      }),
    ]
    if (quote.extras.observacionesTecnicas || quote.observaciones) {
      leftNotes.push(
        new Paragraph({
          spacing: { before: 80 },
          children: [
            new TextRun({ text: 'Observaciones técnicas: ', bold: true, size: 19, color: graphite }),
            new TextRun({
              text: [quote.extras.observacionesTecnicas, quote.observaciones].filter(Boolean).join(' · '),
              size: 19,
              color: '334155',
            }),
          ],
        }),
      )
    }
    const bankP = getBankParagraph(business, graphite)
    if (bankP) leftNotes.push(bankP)

    children.push(buildBottomSplit(leftNotes, buildTotalsBox(totals, quote.incluirIva, graphite)))
  } else if (quote.templateId === 'industrial') {
    const slate = '1e293b'
    children.push(
      buildBannerHeader(business, quote, slate, 'Cotización Técnica / Obra'),
      new Paragraph({ text: '', spacing: { after: 120 } }),
      buildClientCard(quote, slate),
      new Paragraph({ text: '', spacing: { after: 100 } }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 6, color: '334155' },
          bottom: { style: BorderStyle.SINGLE, size: 6, color: '334155' },
          left: { style: BorderStyle.SINGLE, size: 6, color: '334155' },
          right: { style: BorderStyle.SINGLE, size: 6, color: '334155' },
          insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'cbd5e1' },
          insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'cbd5e1' },
        },
        rows: [
          new TableRow({
            children: [
              { k: 'N° ORDEN DE COMPRA', v: quote.extras.ordenCompra || 'Por emitir' },
              { k: 'PLAZO ENTREGA', v: quote.extras.plazo || 'A convenir' },
              { k: 'CONDICIONES PAGO', v: quote.extras.condicionesPago || 'Contado' },
              { k: 'LUGAR / FAENA', v: quote.extras.lugar || quote.client.direccion || 'Por definir' },
            ].map(
              (cell) =>
                new TableCell({
                  width: { size: 25, type: WidthType.PERCENTAGE },
                  margins: CELL_MARGINS,
                  children: [
                    new Paragraph({ children: [new TextRun({ text: cell.k, size: 15, bold: true, color: '64748b' })] }),
                    new Paragraph({ children: [new TextRun({ text: cell.v, size: 18, bold: true, color: '0f172a' })] }),
                  ],
                }),
            ),
          }),
        ],
      }),
      new Paragraph({ text: '', spacing: { after: 140 } }),
      buildItemsTable(quote.items, slate, 'ffffff', '334155', true),
      new Paragraph({ text: '', spacing: { after: 160 } }),
    )

    const leftNotes: Paragraph[] = [
      new Paragraph({
        children: [
          new TextRun({ text: 'Observaciones / Alcance: ', bold: true, size: 19, color: slate }),
          new TextRun({
            text: quote.observaciones || 'Valores expresados en pesos chilenos (CLP).',
            size: 19,
            color: '334155',
          }),
        ],
      }),
    ]
    const bankP = getBankParagraph(business, slate)
    if (bankP) leftNotes.push(bankP)

    children.push(buildBottomSplit(leftNotes, buildTotalsBox(totals, quote.incluirIva, slate)))
    children.push(
      new Paragraph({ text: '', spacing: { after: 320 } }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: NO_BORDERS,
        rows: [
          new TableRow({
            children: [
              `Emitido por: ${business.nombre || 'Tu Negocio / Empresa'}`,
              'Aceptación Cliente (Nombre / Firma / Timbre)',
            ].map(
              (sig) =>
                new TableCell({
                  width: { size: 50, type: WidthType.PERCENTAGE },
                  margins: { top: 200, bottom: 40, left: 200, right: 200 },
                  borders: {
                    ...NO_BORDERS,
                    top: { style: BorderStyle.SINGLE, size: 6, color: '334155' },
                  },
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: sig, size: 18, bold: true, color: '334155' })],
                    }),
                  ],
                }),
            ),
          }),
        ],
      }),
    )
  } else if (quote.templateId === 'minimalista') {
    const charcoal = '18181b'
    const logo = buildLogoParagraph(business.logoBase64)
    children.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: {
          ...NO_BORDERS,
          bottom: { style: BorderStyle.SINGLE, size: 8, color: 'e4e4e7' },
        },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: 60, type: WidthType.PERCENTAGE },
                margins: { top: 40, bottom: 160, left: 0, right: 80 },
                children: [
                  ...(logo ? [logo] : []),
                  new Paragraph({
                    children: [new TextRun({ text: business.nombre || 'Tu Negocio / Empresa', bold: true, size: 28, color: charcoal })],
                  }),
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: [business.telefono, business.correo, business.rut ? `RUT ${business.rut}` : '']
                          .filter(Boolean)
                          .join(' · '),
                        size: 18,
                        color: '71717a',
                      }),
                    ],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 40, type: WidthType.PERCENTAGE },
                margins: { top: 40, bottom: 160, left: 80, right: 0 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: `COTIZACIÓN #${quote.folio}`, bold: true, size: 22, color: charcoal })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: formatDateCL(quote.fecha), size: 19, color: '52525b' })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: `Válida por ${quote.validez || '15 días'}`, size: 18, color: 'a1a1aa' })],
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
      new Paragraph({
        spacing: { before: 160, after: 160 },
        children: [
          new TextRun({ text: 'PREPARADO PARA: ', size: 17, bold: true, color: 'a1a1aa' }),
          new TextRun({ text: quote.client.nombre || 'Cliente por definir', size: 22, bold: true, color: charcoal }),
          ...(quote.client.telefono || quote.client.correo
            ? [
                new TextRun({
                  text: `  ·  ${[quote.client.telefono, quote.client.correo].filter(Boolean).join(' · ')}`,
                  size: 18,
                  color: '71717a',
                }),
              ]
            : []),
        ],
      }),
      buildItemsTable(quote.items, charcoal, 'ffffff', 'e4e4e7', false),
      new Paragraph({ text: '', spacing: { after: 180 } }),
    )

    const leftNotes: Paragraph[] = []
    if (quote.observaciones.trim()) {
      leftNotes.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Notas: ', bold: true, size: 19, color: charcoal }),
            new TextRun({ text: quote.observaciones, size: 19, color: '52525b' }),
          ],
        }),
      )
    }
    const bankP = getBankParagraph(business, charcoal)
    if (bankP) leftNotes.push(bankP)

    children.push(buildBottomSplit(leftNotes, buildTotalsBox(totals, quote.incluirIva, charcoal)))
  } else {
    // Clásica Corporativa
    const navy = '1e3a8a'
    children.push(
      buildBannerHeader(business, quote, navy),
      new Paragraph({ text: '', spacing: { after: 140 } }),
      buildClientCard(quote, navy),
      new Paragraph({ text: '', spacing: { after: 140 } }),
      buildItemsTable(quote.items, navy, 'ffffff', 'cbd5e1', false),
      new Paragraph({ text: '', spacing: { after: 160 } }),
    )

    const leftNotes: Paragraph[] = []
    if (quote.observaciones.trim()) {
      leftNotes.push(
        new Paragraph({
          children: [
            new TextRun({ text: 'Observaciones: ', bold: true, size: 19, color: navy }),
            new TextRun({ text: quote.observaciones, size: 19, color: '334155' }),
          ],
        }),
      )
    }
    const bankP = getBankParagraph(business, navy)
    if (bankP) leftNotes.push(bankP)

    children.push(buildBottomSplit(leftNotes, buildTotalsBox(totals, quote.incluirIva, navy)))
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: 720, right: 720, bottom: 720, left: 720 },
          },
        },
        children,
      },
    ],
  })

  const blob = await Packer.toBlob(doc)
  const clientSlug = quote.client.nombre.trim() ? `_${sanitizeFileName(quote.client.nombre)}` : ''
  saveAs(blob, `Cotizacion_${quote.folio}${clientSlug}.docx`)
}
