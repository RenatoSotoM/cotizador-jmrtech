import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  Packer,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx'
import { saveAs } from 'file-saver'
import type { BusinessConfig, QuoteData, QuoteItem } from '../../types/quote'
import { calculateItemTotal, formatCLP, sanitizeFileName } from '../formatters'
import { buildQuoteExportModel, type NormalizedQuoteExportModel } from './templateSpecs'

// Exact A4 Portrait geometry in dxa (twips): 210mm x 297mm
const A4_WIDTH_DXA = 11906
const A4_HEIGHT_DXA = 16838
const PAGE_MARGIN_DXA = 680 // ~12mm uniform margins
const CONTENT_WIDTH_DXA = A4_WIDTH_DXA - PAGE_MARGIN_DXA * 2 // 10546 dxa

const CELL_PAD = { top: 95, bottom: 95, left: 130, right: 130 }
const COMPACT_PAD = { top: 75, bottom: 75, left: 110, right: 110 }

const NONE_BORDER = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
const NO_TABLE_BORDERS = {
  top: NONE_BORDER,
  bottom: NONE_BORDER,
  left: NONE_BORDER,
  right: NONE_BORDER,
  insideHorizontal: NONE_BORDER,
  insideVertical: NONE_BORDER,
}

function solidBorder(color: string, size = 6) {
  return { style: BorderStyle.SINGLE, size, color }
}

function decodeLogo(dataUrl: string | null): { bytes: Uint8Array; type: 'png' | 'jpg' } | null {
  if (!dataUrl) return null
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

function logoRun(dataUrl: string | null, sizePx = 54): ImageRun | null {
  const decoded = decodeLogo(dataUrl)
  if (!decoded) return null
  return new ImageRun({
    data: decoded.bytes,
    type: decoded.type,
    transformation: { width: sizePx, height: sizePx },
  })
}

function spacer(afterDxa = 140): Paragraph {
  return new Paragraph({
    spacing: { before: 0, after: afterDxa, line: 240 },
    children: [],
  })
}

function fixedTable(
  columnWidths: number[],
  rows: TableRow[],
  borders: Record<string, { style: (typeof BorderStyle)[keyof typeof BorderStyle]; size: number; color: string }>,
  totalWidth = CONTENT_WIDTH_DXA,
): Table {
  return new Table({
    layout: TableLayoutType.FIXED,
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths,
    borders,
    rows,
  })
}

function dxaCell(
  widthDxa: number,
  children: Paragraph[],
  options: {
    bgHex?: string
    margins?: { top: number; bottom: number; left: number; right: number }
    vAlign?: (typeof VerticalAlign)[keyof typeof VerticalAlign]
    borders?: Record<string, { style: (typeof BorderStyle)[keyof typeof BorderStyle]; size: number; color: string }>
    rowSpan?: number
    columnSpan?: number
  } = {},
): TableCell {
  return new TableCell({
    width: { size: widthDxa, type: WidthType.DXA },
    margins: options.margins ?? CELL_PAD,
    verticalAlign: options.vAlign ?? VerticalAlign.CENTER,
    ...(options.bgHex ? { shading: { type: ShadingType.SOLID, color: options.bgHex } } : {}),
    ...(options.borders ? { borders: options.borders } : {}),
    ...(options.rowSpan ? { rowSpan: options.rowSpan } : {}),
    ...(options.columnSpan ? { columnSpan: options.columnSpan } : {}),
    children,
  })
}

function buildSplitBottom(
  leftWidth: number,
  rightWidth: number,
  leftContent: (Paragraph | Table)[],
  rightContent: (Paragraph | Table)[],
): Table {
  return fixedTable(
    [leftWidth, rightWidth],
    [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: leftWidth, type: WidthType.DXA },
            margins: { top: 0, bottom: 0, left: 0, right: 200 },
            verticalAlign: VerticalAlign.TOP,
            children: leftContent.length > 0 ? leftContent : [new Paragraph({ children: [] })],
          }),
          new TableCell({
            width: { size: rightWidth, type: WidthType.DXA },
            margins: { top: 0, bottom: 0, left: 0, right: 0 },
            verticalAlign: VerticalAlign.TOP,
            children: rightContent,
          }),
        ],
      }),
    ],
    NO_TABLE_BORDERS,
  )
}

function buildBoxedNote(title: string, body: string, titleHex: string, bgHex: string, borderHex: string, leftAccentHex?: string, font?: string): Table {
  const border = solidBorder(borderHex, 4)
  return fixedTable(
    [5600],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            5600,
            [
              new Paragraph({
                keepNext: true,
                spacing: { after: 40 },
                children: [new TextRun({ text: title.toUpperCase(), bold: true, size: 16, color: titleHex, font })],
              }),
              new Paragraph({
                spacing: { after: 0 },
                children: [new TextRun({ text: body, size: 18, color: '334155', font })],
              }),
            ],
            {
              bgHex,
              margins: COMPACT_PAD,
              borders: {
                top: leftAccentHex ? NONE_BORDER : border,
                bottom: leftAccentHex ? NONE_BORDER : border,
                right: leftAccentHex ? NONE_BORDER : border,
                left: leftAccentHex ? solidBorder(leftAccentHex, 18) : border,
              },
            },
          ),
        ],
      }),
    ],
    NO_TABLE_BORDERS,
    5600,
  )
}

/* ============================================================================
 * 1. CLÁSICA CORPORATIVA
 * ============================================================================ */
function buildClasicaDoc(quote: QuoteData, business: BusinessConfig, m: NormalizedQuoteExportModel): (Paragraph | Table)[] {
  const navy = m.spec.headerBgHex
  const accent = m.spec.accentHex
  const logo = logoRun(business.logoBase64, 58)

  const headerWidths = logo ? [1150, 5850, 3546] : [7000, 3546]
  const bizParagraphs = [
    new Paragraph({
      spacing: { after: 30 },
      children: [new TextRun({ text: m.businessName, bold: true, size: 28, color: 'FFFFFF' })],
    }),
    ...(business.giro
      ? [
          new Paragraph({
            spacing: { after: 30 },
            children: [new TextRun({ text: business.giro, size: 18, color: 'DBEAFE' })],
          }),
        ]
      : []),
    new Paragraph({
      spacing: { after: business.direccion ? 20 : 0 },
      children: [
        new TextRun({
          text: [business.rut ? `RUT: ${business.rut}` : '', business.telefono, business.correo].filter(Boolean).join(' · ') || '—',
          size: 17,
          color: 'BFDBFE',
        }),
      ],
    }),
    ...(business.direccion
      ? [
          new Paragraph({
            spacing: { after: 0 },
            children: [new TextRun({ text: business.direccion, size: 17, color: 'BFDBFE' })],
          }),
        ]
      : []),
  ]

  const folioParagraphs = [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 20 },
      children: [new TextRun({ text: 'COTIZACIÓN', size: 17, bold: true, color: '93C5FD' })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 40 },
      children: [new TextRun({ text: `N° ${quote.folio}`, bold: true, size: 32, color: 'FFFFFF' })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 20 },
      children: [new TextRun({ text: `Fecha: ${m.formattedDate}`, size: 18, color: 'DBEAFE' })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 0 },
      children: [new TextRun({ text: `Validez: ${m.validityLabel}`, size: 18, color: 'DBEAFE' })],
    }),
  ]

  const headerCells = logo
    ? [
        dxaCell(
          1150,
          [new Paragraph({ alignment: AlignmentType.CENTER, children: [logo] })],
          { bgHex: navy, margins: { top: 180, bottom: 180, left: 220, right: 60 } },
        ),
        dxaCell(5850, bizParagraphs, { bgHex: navy, margins: { top: 180, bottom: 180, left: 80, right: 100 } }),
        dxaCell(3546, folioParagraphs, { bgHex: navy, margins: { top: 180, bottom: 180, left: 100, right: 220 } }),
      ]
    : [
        dxaCell(7000, bizParagraphs, { bgHex: navy, margins: { top: 180, bottom: 180, left: 220, right: 100 } }),
        dxaCell(3546, folioParagraphs, { bgHex: navy, margins: { top: 180, bottom: 180, left: 100, right: 220 } }),
      ]

  const headerTable = fixedTable(headerWidths, [new TableRow({ cantSplit: true, children: headerCells })], {
    ...NO_TABLE_BORDERS,
    bottom: solidBorder(accent, 24),
  })

  // Client & Contact Card
  const clientCard = fixedTable(
    [5273, 5273],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            5273,
            [
              new Paragraph({
                spacing: { after: 50 },
                children: [new TextRun({ text: 'CLIENTE', bold: true, size: 16, color: navy })],
              }),
              new Paragraph({
                spacing: { after: 30 },
                children: [new TextRun({ text: m.clientName, bold: true, size: 22, color: '0F172A' })],
              }),
              ...(quote.client.rut
                ? [
                    new Paragraph({
                      spacing: { after: 20 },
                      children: [new TextRun({ text: `RUT: ${quote.client.rut}`, size: 18, color: '475569' })],
                    }),
                  ]
                : []),
              ...(quote.client.direccion
                ? [
                    new Paragraph({
                      spacing: { after: 0 },
                      children: [new TextRun({ text: quote.client.direccion, size: 18, color: '475569' })],
                    }),
                  ]
                : []),
            ],
            { bgHex: 'F8FAFC', margins: { top: 120, bottom: 120, left: 160, right: 120 }, vAlign: VerticalAlign.TOP },
          ),
          dxaCell(
            5273,
            [
              new Paragraph({
                spacing: { after: 50 },
                children: [new TextRun({ text: 'CONTACTO', bold: true, size: 16, color: navy })],
              }),
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: `Atención: ${quote.client.contacto || '—'}`, size: 18, color: '334155' })],
              }),
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: `Teléfono: ${quote.client.telefono || '—'}`, size: 18, color: '334155' })],
              }),
              new Paragraph({
                spacing: { after: 0 },
                children: [new TextRun({ text: `Correo: ${quote.client.correo || '—'}`, size: 18, color: '334155' })],
              }),
            ],
            { bgHex: 'F8FAFC', margins: { top: 120, bottom: 120, left: 120, right: 160 }, vAlign: VerticalAlign.TOP },
          ),
        ],
      }),
    ],
    {
      top: solidBorder('E2E8F0', 6),
      bottom: solidBorder('E2E8F0', 6),
      left: solidBorder('E2E8F0', 6),
      right: solidBorder('E2E8F0', 6),
      insideHorizontal: NONE_BORDER,
      insideVertical: NONE_BORDER,
    },
  )

  // Formal Items Table (5 cols summing 10546)
  const colW = [5146, 950, 950, 1700, 1800]
  const itemRows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['Descripción', 'Cant.', 'Unidad', 'V. Unitario', 'Subtotal'].map((label, idx) =>
        dxaCell(
          colW[idx],
          [
            new Paragraph({
              alignment: idx >= 3 ? AlignmentType.RIGHT : idx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
              children: [new TextRun({ text: label, bold: true, size: 19, color: navy })],
            }),
          ],
          {
            bgHex: 'EFF6FF',
            borders: {
              top: NONE_BORDER,
              left: NONE_BORDER,
              right: NONE_BORDER,
              bottom: solidBorder(navy, 12),
            },
          },
        ),
      ),
    }),
    ...quote.items.map((item, idx) => {
      const bg = idx % 2 === 1 ? 'F8FAFC' : 'FFFFFF'
      const cellBorder = { top: NONE_BORDER, left: NONE_BORDER, right: NONE_BORDER, bottom: solidBorder('E2E8F0', 4) }
      return new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            colW[0],
            [
              new Paragraph({
                children: [
                  new TextRun({
                    text: item.descripcion || 'Ítem sin descripción',
                    size: 19,
                    color: item.descripcion ? '0F172A' : '94A3B8',
                  }),
                ],
              }),
            ],
            { bgHex: bg, borders: cellBorder },
          ),
          dxaCell(
            colW[1],
            [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(item.cantidad), size: 19, color: '334155' })] })],
            { bgHex: bg, borders: cellBorder },
          ),
          dxaCell(
            colW[2],
            [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.unidad || 'un', size: 19, color: '64748B' })] })],
            { bgHex: bg, borders: cellBorder },
          ),
          dxaCell(
            colW[3],
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 19, color: '334155' })] })],
            { bgHex: bg, borders: cellBorder },
          ),
          dxaCell(
            colW[4],
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 19, color: '0F172A' })],
              }),
            ],
            { bgHex: bg, borders: cellBorder },
          ),
        ],
      })
    }),
  ]

  const itemsTable = fixedTable(colW, itemRows, {
    ...NO_TABLE_BORDERS,
    bottom: solidBorder('CBD5E1', 6),
  })

  // Bottom split: Obs (5800) + Totals Box (4746)
  const leftNodes: (Paragraph | Table)[] = quote.observaciones.trim()
    ? [buildBoxedNote('Observaciones', quote.observaciones, navy, 'F8FAFC', 'E2E8F0', navy)]
    : []

  const totColW = [2446, 2300]
  const totRows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Subtotal Neto', size: 19, color: '475569' })] })], { margins: COMPACT_PAD }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.neto), bold: true, size: 19 })] })],
          { margins: COMPACT_PAD },
        ),
      ],
    }),
  ]
  if (quote.incluirIva) {
    totRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 19, color: '475569' })] })], { margins: COMPACT_PAD }),
          dxaCell(
            totColW[1],
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.iva), bold: true, size: 19 })] })],
            { margins: COMPACT_PAD },
          ),
        ],
      }),
    )
  }
  totRows.push(
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, size: 22, color: 'FFFFFF' })] })], {
          bgHex: navy,
          margins: CELL_PAD,
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.total), bold: true, size: 22, color: 'FFFFFF' })] })],
          { bgHex: navy, margins: CELL_PAD },
        ),
      ],
    }),
  )

  const totalsBox = fixedTable(
    totColW,
    totRows,
    {
      top: solidBorder('CBD5E1', 6),
      bottom: solidBorder(navy, 6),
      left: solidBorder('CBD5E1', 6),
      right: solidBorder('CBD5E1', 6),
      insideHorizontal: solidBorder('E2E8F0', 4),
      insideVertical: NONE_BORDER,
    },
    4746,
  )

  const footerBar = fixedTable(
    [7100, 3446],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            7100,
            [
              new Paragraph({
                children: m.hasBank
                  ? [
                      new TextRun({ text: 'Datos para transferencia: ', bold: true, size: 18, color: navy }),
                      new TextRun({
                        text: `${m.bankLine}${business.rut ? ` · RUT ${business.rut}` : ''}`,
                        size: 18,
                        color: '475569',
                      }),
                    ]
                  : [new TextRun({ text: 'Gracias por su preferencia.', size: 18, color: '475569' })],
              }),
            ],
            { bgHex: 'F8FAFC', margins: { top: 110, bottom: 110, left: 160, right: 80 } },
          ),
          dxaCell(
            3446,
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: `Documento válido por ${m.validityLabel}`, size: 17, color: '64748B' })],
              }),
            ],
            { bgHex: 'F8FAFC', margins: { top: 110, bottom: 110, left: 80, right: 160 } },
          ),
        ],
      }),
    ],
    {
      ...NO_TABLE_BORDERS,
      top: solidBorder('E2E8F0', 6),
    },
  )

  return [
    headerTable,
    spacer(160),
    clientCard,
    spacer(160),
    itemsTable,
    spacer(180),
    buildSplitBottom(5800, 4746, leftNodes, [totalsBox]),
    spacer(220),
    footerBar,
  ]
}

/* ============================================================================
 * 2. MINIMALISTA EMPRENDEDOR
 * ============================================================================ */
function buildMinimalistaDoc(quote: QuoteData, business: BusinessConfig, m: NormalizedQuoteExportModel): (Paragraph | Table)[] {
  const charcoal = '18181B'
  const logo = logoRun(business.logoBase64, 52)
  const headerWidths = logo ? [1050, 5950, 3546] : [7000, 3546]

  const bizNodes = [
    new Paragraph({
      spacing: { after: 30 },
      children: [new TextRun({ text: m.businessName, bold: true, size: 28, color: charcoal })],
    }),
    new Paragraph({
      spacing: { after: 20 },
      children: [
        new TextRun({
          text: [business.telefono, business.correo].filter(Boolean).join(' · ') || business.giro || '',
          size: 18,
          color: '71717A',
        }),
      ],
    }),
    ...(business.rut
      ? [
          new Paragraph({
            spacing: { after: 0 },
            children: [new TextRun({ text: `RUT ${business.rut}`, size: 17, color: 'A1A1AA' })],
          }),
        ]
      : []),
  ]

  const rightNodes = [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: `  COTIZACIÓN #${quote.folio}  `,
          bold: true,
          size: 18,
          color: 'FFFFFF',
          shading: { type: ShadingType.SOLID, color: charcoal, fill: charcoal },
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 20 },
      children: [new TextRun({ text: m.formattedDate, size: 19, color: '52525B' })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 0 },
      children: [new TextRun({ text: `Válida por ${m.validityLabel}`, size: 17, color: 'A1A1AA' })],
    }),
  ]

  const headerCells = logo
    ? [
        dxaCell(1050, [new Paragraph({ children: [logo] })], { margins: { top: 40, bottom: 120, left: 0, right: 80 } }),
        dxaCell(5950, bizNodes, { margins: { top: 40, bottom: 120, left: 40, right: 100 } }),
        dxaCell(3546, rightNodes, { margins: { top: 40, bottom: 120, left: 80, right: 0 } }),
      ]
    : [
        dxaCell(7000, bizNodes, { margins: { top: 40, bottom: 120, left: 0, right: 100 } }),
        dxaCell(3546, rightNodes, { margins: { top: 40, bottom: 120, left: 80, right: 0 } }),
      ]

  const headerTable = fixedTable(headerWidths, [new TableRow({ cantSplit: true, children: headerCells })], NO_TABLE_BORDERS)

  // Client Strip
  const clientStrip = fixedTable(
    [6400, 4146],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            6400,
            [
              new Paragraph({
                spacing: { after: 25 },
                children: [new TextRun({ text: 'PREPARADO PARA', size: 16, bold: true, color: 'A1A1AA' })],
              }),
              new Paragraph({
                spacing: { after: 25 },
                children: [new TextRun({ text: m.clientName, size: 24, bold: true, color: charcoal })],
              }),
              ...(quote.client.contacto || quote.client.rut
                ? [
                    new Paragraph({
                      spacing: { after: 0 },
                      children: [
                        new TextRun({
                          text: [quote.client.contacto, quote.client.rut ? `RUT ${quote.client.rut}` : ''].filter(Boolean).join(' · '),
                          size: 18,
                          color: '71717A',
                        }),
                      ],
                    }),
                  ]
                : []),
            ],
            { margins: { top: 130, bottom: 130, left: 0, right: 100 } },
          ),
          dxaCell(
            4146,
            [
              ...(quote.client.telefono
                ? [
                    new Paragraph({
                      alignment: AlignmentType.RIGHT,
                      spacing: { after: 20 },
                      children: [new TextRun({ text: quote.client.telefono, size: 18, color: '52525B' })],
                    }),
                  ]
                : []),
              ...(quote.client.correo
                ? [
                    new Paragraph({
                      alignment: AlignmentType.RIGHT,
                      spacing: { after: 0 },
                      children: [new TextRun({ text: quote.client.correo, size: 18, color: '52525B' })],
                    }),
                  ]
                : []),
            ],
            { margins: { top: 130, bottom: 130, left: 100, right: 0 } },
          ),
        ],
      }),
    ],
    {
      ...NO_TABLE_BORDERS,
      top: solidBorder('E4E4E7', 6),
      bottom: solidBorder('E4E4E7', 6),
    },
  )

  // Clean 4-column list matching preview (Detalle | Cant. | Unitario | Total)
  const colW = [5846, 1300, 1650, 1750]
  const itemRows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['DETALLE', 'CANT.', 'UNITARIO', 'TOTAL'].map((label, idx) =>
        dxaCell(
          colW[idx],
          [
            new Paragraph({
              alignment: idx >= 2 ? AlignmentType.RIGHT : idx === 1 ? AlignmentType.CENTER : AlignmentType.LEFT,
              children: [new TextRun({ text: label, bold: true, size: 16, color: 'A1A1AA' })],
            }),
          ],
          {
            margins: { top: 80, bottom: 90, left: idx === 0 ? 0 : 80, right: idx === 3 ? 0 : 80 },
            borders: { ...NO_TABLE_BORDERS, bottom: solidBorder(charcoal, 12) },
          },
        ),
      ),
    }),
    ...quote.items.map((item) => {
      const rowBorder = { ...NO_TABLE_BORDERS, bottom: solidBorder('F4F4F5', 4) }
      return new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            colW[0],
            [
              new Paragraph({
                children: [
                  new TextRun({
                    text: item.descripcion || 'Ítem sin descripción',
                    size: 20,
                    color: item.descripcion ? charcoal : 'A1A1AA',
                  }),
                ],
              }),
            ],
            { margins: { top: 110, bottom: 110, left: 0, right: 100 }, borders: rowBorder },
          ),
          dxaCell(
            colW[1],
            [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: `${item.cantidad} ${item.unidad || 'un'}`, size: 19, color: '52525B' })],
              }),
            ],
            { margins: { top: 110, bottom: 110, left: 80, right: 80 }, borders: rowBorder },
          ),
          dxaCell(
            colW[2],
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 19, color: '71717A' })],
              }),
            ],
            { margins: { top: 110, bottom: 110, left: 80, right: 80 }, borders: rowBorder },
          ),
          dxaCell(
            colW[3],
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 20, color: charcoal })],
              }),
            ],
            { margins: { top: 110, bottom: 110, left: 80, right: 0 }, borders: rowBorder },
          ),
        ],
      })
    }),
  ]

  const itemsTable = fixedTable(colW, itemRows, NO_TABLE_BORDERS)

  // Bottom split: Notes & Transfer left, clean top-bordered totals right
  const leftNodes: Paragraph[] = []
  if (quote.observaciones.trim()) {
    leftNodes.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [
          new TextRun({ text: 'Notas: ', bold: true, size: 19, color: charcoal }),
          new TextRun({ text: quote.observaciones, size: 19, color: '52525B' }),
        ],
      }),
    )
  }
  if (m.hasBank) {
    leftNodes.push(
      new Paragraph({
        spacing: { after: 0 },
        children: [
          new TextRun({ text: 'Transferencia: ', bold: true, size: 19, color: charcoal }),
          new TextRun({ text: m.bankLine, size: 19, color: '52525B' }),
        ],
      }),
    )
  }

  const totColW = [2200, 2146]
  const totRows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Neto', size: 19, color: '52525B' })] })], {
          margins: { top: 100, bottom: 40, left: 0, right: 80 },
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.neto), size: 19, color: '52525B' })] })],
          { margins: { top: 100, bottom: 40, left: 80, right: 0 } },
        ),
      ],
    }),
  ]
  if (quote.incluirIva) {
    totRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 19, color: '52525B' })] })], {
            margins: { top: 40, bottom: 60, left: 0, right: 80 },
          }),
          dxaCell(
            totColW[1],
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.iva), size: 19, color: '52525B' })] })],
            { margins: { top: 40, bottom: 60, left: 80, right: 0 } },
          ),
        ],
      }),
    )
  }
  totRows.push(
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Total', bold: true, size: 28, color: charcoal })] })], {
          margins: { top: 80, bottom: 40, left: 0, right: 80 },
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.total), bold: true, size: 28, color: charcoal })] })],
          { margins: { top: 80, bottom: 40, left: 80, right: 0 } },
        ),
      ],
    }),
  )

  const totalsTable = fixedTable(
    totColW,
    totRows,
    { ...NO_TABLE_BORDERS, top: solidBorder(charcoal, 12) },
    4346,
  )

  return [
    headerTable,
    spacer(160),
    clientStrip,
    spacer(180),
    itemsTable,
    spacer(240),
    buildSplitBottom(6200, 4346, leftNodes, [totalsTable]),
  ]
}

/* ============================================================================
 * 3. SERVICIOS TÉCNICOS / MANTENCIÓN
 * ============================================================================ */
function buildTecnicoSectionTable(
  title: string,
  items: QuoteItem[],
  barBgHex: string,
  barTextHex: string,
): Table {
  const colW = [5146, 950, 950, 1700, 1800]
  const border = solidBorder('CBD5E1', 4)

  const rows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: [
        dxaCell(
          colW[0] + colW[1] + colW[2] + colW[3],
          [new Paragraph({ children: [new TextRun({ text: title.toUpperCase(), bold: true, size: 17, color: barTextHex })] })],
          { columnSpan: 4, bgHex: barBgHex, margins: COMPACT_PAD },
        ),
        dxaCell(
          colW[4],
          [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: `${items.length} ítem(s)`, bold: true, size: 16, color: barTextHex })],
            }),
          ],
          { bgHex: barBgHex, margins: COMPACT_PAD },
        ),
      ],
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['Descripción', 'Cant.', 'Unid.', 'Unitario', 'Subtotal'].map((label, idx) =>
        dxaCell(
          colW[idx],
          [
            new Paragraph({
              alignment: idx >= 3 ? AlignmentType.RIGHT : idx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
              children: [new TextRun({ text: label, bold: true, size: 18, color: '475569' })],
            }),
          ],
          { bgHex: 'F8FAFC', margins: COMPACT_PAD, borders: { top: border, bottom: border, left: NONE_BORDER, right: NONE_BORDER } },
        ),
      ),
    }),
  ]

  if (items.length === 0) {
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            CONTENT_WIDTH_DXA,
            [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: 'Sin ítems en esta sección', italics: true, size: 18, color: '94A3B8' })],
              }),
            ],
            { columnSpan: 5, margins: COMPACT_PAD },
          ),
        ],
      }),
    )
  } else {
    items.forEach((item) => {
      rows.push(
        new TableRow({
          cantSplit: true,
          children: [
            dxaCell(
              colW[0],
              [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: item.descripcion || 'Sin descripción',
                      size: 18,
                      color: item.descripcion ? '0F172A' : '94A3B8',
                    }),
                  ],
                }),
              ],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[1],
              [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(item.cantidad), size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[2],
              [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.unidad || 'un', size: 18, color: '64748B' })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[3],
              [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[4],
              [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
          ],
        }),
      )
    })
  }

  return fixedTable(colW, rows, {
    top: border,
    bottom: border,
    left: border,
    right: border,
    insideHorizontal: solidBorder('E2E8F0', 4),
    insideVertical: NONE_BORDER,
  })
}

function buildTecnicoDoc(quote: QuoteData, business: BusinessConfig, m: NormalizedQuoteExportModel): (Paragraph | Table)[] {
  const graphite = '334155'
  const amber = 'D97706'
  const logo = logoRun(business.logoBase64, 54)
  const headerWidths = logo ? [1100, 5600, 3846] : [6700, 3846]

  const bizParagraphs = [
    new Paragraph({
      spacing: { after: 25 },
      children: [new TextRun({ text: m.businessName, bold: true, size: 28, color: 'FFFFFF' })],
    }),
    new Paragraph({
      spacing: { after: 25 },
      children: [new TextRun({ text: business.giro || 'Servicios Técnicos y Mantención', size: 18, color: 'CBD5E1' })],
    }),
    new Paragraph({
      spacing: { after: 0 },
      children: [
        new TextRun({
          text: [business.rut ? `RUT ${business.rut}` : '', business.telefono, business.correo].filter(Boolean).join(' · ') || '—',
          size: 17,
          color: '94A3B8',
        }),
      ],
    }),
  ]

  const folioParagraphs = [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: ` ORDEN / COTIZACIÓN N° ${quote.folio} `,
          bold: true,
          size: 17,
          color: 'FFFFFF',
          shading: { type: ShadingType.SOLID, color: amber, fill: amber },
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 20 },
      children: [new TextRun({ text: `Emisión: ${m.formattedDate}`, size: 18, color: 'E2E8F0' })],
    }),
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      spacing: { after: 0 },
      children: [new TextRun({ text: `Validez: ${m.validityLabel}`, size: 18, color: 'CBD5E1' })],
    }),
  ]

  const headerCells = logo
    ? [
        dxaCell(1100, [new Paragraph({ alignment: AlignmentType.CENTER, children: [logo] })], {
          bgHex: graphite,
          margins: { top: 160, bottom: 160, left: 180, right: 60 },
        }),
        dxaCell(5600, bizParagraphs, { bgHex: graphite, margins: { top: 160, bottom: 160, left: 80, right: 80 } }),
        dxaCell(3846, folioParagraphs, { bgHex: graphite, margins: { top: 160, bottom: 160, left: 80, right: 180 } }),
      ]
    : [
        dxaCell(6700, bizParagraphs, { bgHex: graphite, margins: { top: 160, bottom: 160, left: 180, right: 80 } }),
        dxaCell(3846, folioParagraphs, { bgHex: graphite, margins: { top: 160, bottom: 160, left: 80, right: 180 } }),
      ]

  const headerTable = fixedTable(headerWidths, [new TableRow({ cantSplit: true, children: headerCells })], {
    ...NO_TABLE_BORDERS,
    bottom: solidBorder(amber, 30),
  })

  // Client Box
  const clientBox = fixedTable(
    [5600, 4946],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            5600,
            [
              new Paragraph({
                spacing: { after: 30 },
                children: [new TextRun({ text: 'DATOS DEL CLIENTE', bold: true, size: 16, color: amber })],
              }),
              new Paragraph({
                spacing: { after: 25 },
                children: [new TextRun({ text: m.clientName, bold: true, size: 22, color: '0F172A' })],
              }),
              ...(quote.client.direccion
                ? [new Paragraph({ children: [new TextRun({ text: quote.client.direccion, size: 18, color: '475569' })] })]
                : []),
            ],
            { bgHex: 'F8FAFC', margins: COMPACT_PAD, vAlign: VerticalAlign.TOP },
          ),
          dxaCell(
            4946,
            [
              new Paragraph({
                spacing: { after: 25 },
                children: [
                  new TextRun({ text: 'RUT: ', bold: true, size: 18, color: '334155' }),
                  new TextRun({ text: quote.client.rut || '—', size: 18, color: '334155' }),
                ],
              }),
              new Paragraph({
                spacing: { after: 25 },
                children: [
                  new TextRun({ text: 'Contacto: ', bold: true, size: 18, color: '334155' }),
                  new TextRun({ text: quote.client.contacto || '—', size: 18, color: '334155' }),
                ],
              }),
              new Paragraph({
                spacing: { after: 0 },
                children: [
                  new TextRun({ text: 'Fono / Correo: ', bold: true, size: 18, color: '334155' }),
                  new TextRun({
                    text: [quote.client.telefono, quote.client.correo].filter(Boolean).join(' · ') || '—',
                    size: 18,
                    color: '334155',
                  }),
                ],
              }),
            ],
            { bgHex: 'F8FAFC', margins: COMPACT_PAD, vAlign: VerticalAlign.TOP },
          ),
        ],
      }),
    ],
    {
      top: solidBorder('CBD5E1', 6),
      bottom: solidBorder('CBD5E1', 6),
      left: solidBorder('CBD5E1', 6),
      right: solidBorder('CBD5E1', 6),
      insideHorizontal: NONE_BORDER,
      insideVertical: NONE_BORDER,
    },
  )

  // Left: Warranty + Tech Obs; Right: Totals
  const leftNodes: (Paragraph | Table)[] = [
    buildBoxedNote(
      'Garantía del Servicio',
      quote.extras.garantia || '90 días por mano de obra',
      'B45309',
      'FFFBEB',
      'FDE68A',
    ),
  ]
  const techNotes = [quote.extras.observacionesTecnicas, quote.observaciones].filter((s) => s.trim()).join('\n')
  if (techNotes) {
    leftNodes.push(spacer(90))
    leftNodes.push(buildBoxedNote('Observaciones Técnicas', techNotes, graphite, 'F8FAFC', 'CBD5E1'))
  }

  const totColW = [2446, 2300]
  const totRows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Neto', size: 19 })] })], { margins: COMPACT_PAD }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.neto), bold: true, size: 19 })] })],
          { margins: COMPACT_PAD },
        ),
      ],
    }),
  ]
  if (quote.incluirIva) {
    totRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 19 })] })], { margins: COMPACT_PAD }),
          dxaCell(
            totColW[1],
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.iva), bold: true, size: 19 })] })],
            { margins: COMPACT_PAD },
          ),
        ],
      }),
    )
  }
  totRows.push(
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, size: 22, color: 'FFFFFF' })] })], {
          bgHex: graphite,
          margins: CELL_PAD,
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.total), bold: true, size: 22, color: 'FBBF24' })] })],
          { bgHex: graphite, margins: CELL_PAD },
        ),
      ],
    }),
  )

  const totalsBox = fixedTable(
    totColW,
    totRows,
    {
      top: solidBorder(graphite, 6),
      bottom: solidBorder(graphite, 6),
      left: solidBorder(graphite, 6),
      right: solidBorder(graphite, 6),
      insideHorizontal: solidBorder('E2E8F0', 4),
      insideVertical: NONE_BORDER,
    },
    4746,
  )

  const footerBar = fixedTable(
    [7000, 3546],
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            7000,
            [
              new Paragraph({
                children: [
                  new TextRun({
                    text: m.hasBank ? `Transferencia: ${m.bankLine}` : 'Servicio técnico garantizado',
                    size: 17,
                    color: '475569',
                  }),
                ],
              }),
            ],
            { margins: { top: 90, bottom: 90, left: 0, right: 80 } },
          ),
          dxaCell(
            3546,
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: business.direccion || '', size: 17, color: '475569' })],
              }),
            ],
            { margins: { top: 90, bottom: 90, left: 80, right: 0 } },
          ),
        ],
      }),
    ],
    { ...NO_TABLE_BORDERS, top: solidBorder('CBD5E1', 6) },
  )

  return [
    headerTable,
    spacer(140),
    clientBox,
    spacer(150),
    buildTecnicoSectionTable('1. Mano de Obra / Servicio Técnico', m.laborItems, graphite, 'FFFFFF'),
    spacer(140),
    buildTecnicoSectionTable('2. Repuestos / Materiales', m.partItems, 'FEF3C7', '92400E'),
    spacer(160),
    buildSplitBottom(5800, 4746, leftNodes, [totalsBox]),
    spacer(180),
    footerBar,
  ]
}

/* ============================================================================
 * 4. INDUSTRIAL / OBRA / MAESTRANZA
 * ============================================================================ */
function buildIndustrialDoc(quote: QuoteData, business: BusinessConfig, m: NormalizedQuoteExportModel): (Paragraph | Table)[] {
  const frameHex = '334155'
  const darkSlate = '1E293B'
  const logo = logoRun(business.logoBase64, 52)
  const frameBorder = solidBorder(frameHex, 10)
  const innerBorder = solidBorder('CBD5E1', 4)

  // Header Frame (left white, right #F1F5F9)
  const hdrWidths = logo ? [1000, 5546, 4000] : [6546, 4000]
  const bizParas = [
    new Paragraph({
      spacing: { after: 25 },
      children: [new TextRun({ text: m.businessName.toUpperCase(), bold: true, size: 24, color: '0F172A' })],
    }),
    ...(business.giro
      ? [new Paragraph({ spacing: { after: 25 }, children: [new TextRun({ text: business.giro, size: 17, color: '475569' })] })]
      : []),
    new Paragraph({
      spacing: { after: 20 },
      children: [
        new TextRun({
          text: [business.rut ? `RUT: ${business.rut}` : '', business.telefono, business.correo].filter(Boolean).join(' | ') || '—',
          size: 17,
          color: '334155',
        }),
      ],
    }),
    ...(business.direccion
      ? [new Paragraph({ children: [new TextRun({ text: business.direccion, size: 16, color: '64748B' })] })]
      : []),
  ]
  const techBoxParas = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 25 },
      children: [new TextRun({ text: 'COTIZACIÓN TÉCNICA', bold: true, size: 17, color: frameHex })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 25 },
      children: [new TextRun({ text: `N° ${quote.folio}`, bold: true, size: 30, color: '0F172A' })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: `Fecha: ${m.formattedDate} · Validez: ${m.validityLabel}`, size: 17, color: '475569' })],
    }),
  ]

  const hdrCells = logo
    ? [
        dxaCell(1000, [new Paragraph({ alignment: AlignmentType.CENTER, children: [logo] })], {
          margins: { top: 120, bottom: 120, left: 120, right: 60 },
        }),
        dxaCell(5546, bizParas, {
          margins: { top: 120, bottom: 120, left: 60, right: 100 },
          borders: { right: frameBorder },
        }),
        dxaCell(4000, techBoxParas, { bgHex: 'F1F5F9', margins: { top: 120, bottom: 120, left: 100, right: 100 } }),
      ]
    : [
        dxaCell(6546, bizParas, {
          margins: { top: 120, bottom: 120, left: 140, right: 100 },
          borders: { right: frameBorder },
        }),
        dxaCell(4000, techBoxParas, { bgHex: 'F1F5F9', margins: { top: 120, bottom: 120, left: 100, right: 100 } }),
      ]

  const headerTable = fixedTable(hdrWidths, [new TableRow({ cantSplit: true, children: hdrCells })], {
    top: frameBorder,
    bottom: frameBorder,
    left: frameBorder,
    right: frameBorder,
    insideHorizontal: NONE_BORDER,
    insideVertical: NONE_BORDER,
  })

  // Client + 2x2 Commercial Conditions Matrix (flat 3-col table with rowSpan=2 on Mandante!)
  const matrixWidths = [5273, 2636, 2637]
  const matrixTable = fixedTable(
    matrixWidths,
    [
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            5273,
            [
              new Paragraph({
                spacing: { after: 30 },
                children: [new TextRun({ text: 'MANDANTE / CLIENTE', bold: true, size: 15, color: '475569' })],
              }),
              new Paragraph({
                spacing: { after: 25 },
                children: [new TextRun({ text: m.clientName, bold: true, size: 21, color: '0F172A' })],
              }),
              new Paragraph({
                spacing: { after: 20 },
                children: [
                  new TextRun({
                    text: `RUT: ${quote.client.rut || '—'} · At.: ${quote.client.contacto || '—'}`,
                    size: 17,
                    color: '334155',
                  }),
                ],
              }),
              new Paragraph({
                children: [
                  new TextRun({
                    text: `Fono: ${quote.client.telefono || '—'} · ${quote.client.correo || '—'}`,
                    size: 17,
                    color: '334155',
                  }),
                ],
              }),
            ],
            { rowSpan: 2, margins: COMPACT_PAD, vAlign: VerticalAlign.TOP, borders: { right: frameBorder } },
          ),
          dxaCell(
            2636,
            [
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: 'N° ORDEN COMPRA', bold: true, size: 14, color: '64748B' })],
              }),
              new Paragraph({
                children: [new TextRun({ text: quote.extras.ordenCompra || 'Por emitir', bold: true, size: 17, color: '0F172A' })],
              }),
            ],
            { margins: COMPACT_PAD },
          ),
          dxaCell(
            2637,
            [
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: 'PLAZO ENTREGA', bold: true, size: 14, color: '64748B' })],
              }),
              new Paragraph({
                children: [new TextRun({ text: quote.extras.plazo || 'A convenir', bold: true, size: 17, color: '0F172A' })],
              }),
            ],
            { margins: COMPACT_PAD },
          ),
        ],
      }),
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            2636,
            [
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: 'CONDICIONES PAGO', bold: true, size: 14, color: '64748B' })],
              }),
              new Paragraph({
                children: [new TextRun({ text: quote.extras.condicionesPago || 'Contado', bold: true, size: 17, color: '0F172A' })],
              }),
            ],
            { margins: COMPACT_PAD },
          ),
          dxaCell(
            2637,
            [
              new Paragraph({
                spacing: { after: 20 },
                children: [new TextRun({ text: 'LUGAR / FAENA', bold: true, size: 14, color: '64748B' })],
              }),
              new Paragraph({
                children: [
                  new TextRun({
                    text: quote.extras.lugar || quote.client.direccion || 'Por definir',
                    bold: true,
                    size: 17,
                    color: '0F172A',
                  }),
                ],
              }),
            ],
            { margins: COMPACT_PAD },
          ),
        ],
      }),
    ],
    {
      top: NONE_BORDER,
      bottom: frameBorder,
      left: frameBorder,
      right: frameBorder,
      insideHorizontal: solidBorder(frameHex, 4),
      insideVertical: solidBorder(frameHex, 4),
    },
  )

  // Full-bordered 6-column table summing 10546
  const colW = [650, 4746, 900, 900, 1650, 1700]
  const itemRows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['#', 'Descripción / Especificación', 'Cant.', 'Unid.', 'V. Unitario', 'Total'].map((label, idx) =>
        dxaCell(
          colW[idx],
          [
            new Paragraph({
              alignment: idx >= 4 ? AlignmentType.RIGHT : idx === 1 ? AlignmentType.LEFT : AlignmentType.CENTER,
              children: [new TextRun({ text: label, bold: true, size: 18, color: 'FFFFFF' })],
            }),
          ],
          {
            bgHex: darkSlate,
            margins: COMPACT_PAD,
            borders: { insideVertical: solidBorder('475569', 4) },
          },
        ),
      ),
    }),
    ...quote.items.map(
      (item, idx) =>
        new TableRow({
          cantSplit: true,
          children: [
            dxaCell(
              colW[0],
              [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(idx + 1), size: 18, color: '64748B' })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[1],
              [
                new Paragraph({
                  children: [
                    new TextRun({
                      text: item.descripcion || 'Sin descripción',
                      size: 18,
                      color: item.descripcion ? '0F172A' : '94A3B8',
                    }),
                  ],
                }),
              ],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[2],
              [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(item.cantidad), size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[3],
              [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.unidad || 'un', size: 18, color: '475569' })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[4],
              [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
            dxaCell(
              colW[5],
              [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 18 })] })],
              { margins: COMPACT_PAD },
            ),
          ],
        }),
    ),
  ]

  const itemsTable = fixedTable(colW, itemRows, {
    top: NONE_BORDER,
    bottom: frameBorder,
    left: frameBorder,
    right: frameBorder,
    insideHorizontal: innerBorder,
    insideVertical: innerBorder,
  })

  // Bottom Totals + Scope Matrix (flat 3-col table with rowSpan on left Observations cell)
  const botWidths = [6046, 2300, 2200]
  const totalRowSpan = quote.incluirIva ? 3 : 2
  const leftScopeParas = [
    new Paragraph({
      spacing: { after: 30 },
      children: [new TextRun({ text: 'OBSERVACIONES / ALCANCE', bold: true, size: 15, color: '475569' })],
    }),
    new Paragraph({
      spacing: { after: m.hasBank ? 60 : 0 },
      children: [
        new TextRun({
          text: quote.observaciones || 'Valores expresados en pesos chilenos (CLP).',
          size: 18,
          color: '334155',
        }),
      ],
    }),
    ...(m.hasBank
      ? [
          new Paragraph({
            children: [
              new TextRun({ text: 'Transferencia: ', bold: true, size: 18, color: '0F172A' }),
              new TextRun({ text: m.bankLine, size: 18, color: '0F172A' }),
            ],
          }),
        ]
      : []),
  ]

  const botRows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(6046, leftScopeParas, {
          rowSpan: totalRowSpan,
          margins: COMPACT_PAD,
          vAlign: VerticalAlign.TOP,
          borders: { right: frameBorder },
        }),
        dxaCell(2300, [new Paragraph({ children: [new TextRun({ text: 'SUBTOTAL NETO', size: 18 })] })], { margins: COMPACT_PAD }),
        dxaCell(
          2200,
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.neto), bold: true, size: 18 })] })],
          { margins: COMPACT_PAD },
        ),
      ],
    }),
  ]

  if (quote.incluirIva) {
    botRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(2300, [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 18 })] })], { margins: COMPACT_PAD }),
          dxaCell(
            2200,
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.iva), bold: true, size: 18 })] })],
            { margins: COMPACT_PAD },
          ),
        ],
      }),
    )
  }

  botRows.push(
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(2300, [new Paragraph({ children: [new TextRun({ text: 'TOTAL GENERAL', bold: true, size: 20, color: 'FFFFFF' })] })], {
          bgHex: darkSlate,
          margins: CELL_PAD,
        }),
        dxaCell(
          2200,
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.total), bold: true, size: 20, color: 'FFFFFF' })] })],
          { bgHex: darkSlate, margins: CELL_PAD },
        ),
      ],
    }),
  )

  const bottomMatrix = fixedTable(botWidths, botRows, {
    top: NONE_BORDER,
    bottom: frameBorder,
    left: frameBorder,
    right: frameBorder,
    insideHorizontal: innerBorder,
    insideVertical: NONE_BORDER,
  })

  // Double signature frame
  const signatureBox = fixedTable(
    [5273, 5273],
    [
      new TableRow({
        cantSplit: true,
        children: [
          `Emitido por: ${m.businessName}`,
          'Aceptación Cliente (Nombre / Firma / Timbre)',
        ].map((label) =>
          dxaCell(
            5273,
            [
              new Paragraph({ spacing: { after: 320 }, children: [] }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                border: { top: solidBorder(frameHex, 6) },
                spacing: { before: 60 },
                children: [new TextRun({ text: label, bold: true, size: 17, color: '0F172A' })],
              }),
            ],
            { margins: { top: 120, bottom: 140, left: 320, right: 320 } },
          ),
        ),
      }),
    ],
    {
      top: NONE_BORDER,
      bottom: frameBorder,
      left: frameBorder,
      right: frameBorder,
      insideHorizontal: NONE_BORDER,
      insideVertical: NONE_BORDER,
    },
  )

  return [headerTable, matrixTable, itemsTable, bottomMatrix, signatureBox]
}

/* ============================================================================
 * 5. EVENTOS / PACKS
 * ============================================================================ */
function buildEventosDoc(quote: QuoteData, business: BusinessConfig, m: NormalizedQuoteExportModel): (Paragraph | Table)[] {
  const earth = '7C5C43'
  const darkEarth = '433022'
  const serif = 'Georgia'
  const logo = logoRun(business.logoBase64, 56)

  const nodes: (Paragraph | Table)[] = []

  // Editorial centered header
  if (logo) {
    nodes.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [logo],
      }),
    )
  }

  nodes.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 30 },
      children: [new TextRun({ text: m.businessName, bold: true, size: 32, color: darkEarth, font: serif })],
    }),
  )

  if (business.giro) {
    nodes.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [new TextRun({ text: business.giro.toUpperCase(), size: 17, color: earth, font: serif })],
      }),
    )
  }

  nodes.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      border: { bottom: solidBorder('D6CBBD', 6) },
      spacing: { after: 180 },
      children: [
        new TextRun({
          text: [business.telefono, business.correo, business.rut ? `RUT ${business.rut}` : ''].filter(Boolean).join(' · ') || ' ',
          size: 17,
          color: '78685A',
        }),
      ],
    }),
  )

  // Proposal Banner
  nodes.push(
    fixedTable(
      [6400, 4146],
      [
        new TableRow({
          cantSplit: true,
          children: [
            dxaCell(
              6400,
              [
                new Paragraph({
                  spacing: { after: 25 },
                  children: [new TextRun({ text: 'PROPUESTA DE EVENTO / PACK', size: 16, bold: true, color: earth })],
                }),
                new Paragraph({
                  spacing: { after: 20 },
                  children: [new TextRun({ text: m.clientName, bold: true, size: 28, color: darkEarth, font: serif })],
                }),
                ...(quote.client.contacto
                  ? [new Paragraph({ children: [new TextRun({ text: `Atención: ${quote.client.contacto}`, size: 18, color: '6B5B4E' })] })]
                  : []),
              ],
              { margins: { top: 40, bottom: 100, left: 0, right: 100 } },
            ),
            dxaCell(
              4146,
              [
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  spacing: { after: 25 },
                  children: [new TextRun({ text: `Cotización N° ${quote.folio}`, bold: true, size: 22, color: earth })],
                }),
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  spacing: { after: 20 },
                  children: [new TextRun({ text: `Emitida el ${m.formattedDate}`, size: 18, color: '78685A' })],
                }),
                new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ text: `Validez: ${m.validityLabel}`, size: 17, color: '78685A' })],
                }),
              ],
              { margins: { top: 40, bottom: 100, left: 100, right: 0 } },
            ),
          ],
        }),
      ],
      NO_TABLE_BORDERS,
    ),
    spacer(140),
  )

  // Event Details 3-col Pill Strip
  const pillW = [3515, 3515, 3516]
  nodes.push(
    fixedTable(
      pillW,
      [
        new TableRow({
          cantSplit: true,
          children: [
            { label: 'FECHA DEL EVENTO', val: m.formattedEventDate },
            { label: 'N° PERSONAS / INVITADOS', val: quote.extras.numeroPersonas || 'Por confirmar' },
            { label: 'CONTACTO CLIENTE', val: quote.client.telefono || quote.client.correo || '—' },
          ].map((box, idx) =>
            dxaCell(
              pillW[idx],
              [
                new Paragraph({
                  spacing: { after: 25 },
                  children: [new TextRun({ text: box.label, size: 15, bold: true, color: earth })],
                }),
                new Paragraph({
                  children: [new TextRun({ text: box.val, size: 20, bold: true, color: darkEarth })],
                }),
              ],
              { bgHex: 'F3EDE4', margins: { top: 110, bottom: 110, left: 140, right: 140 } },
            ),
          ),
        }),
      ],
      {
        top: solidBorder('E2D7C8', 6),
        bottom: solidBorder('E2D7C8', 6),
        left: solidBorder('E2D7C8', 6),
        right: solidBorder('E2D7C8', 6),
        insideHorizontal: NONE_BORDER,
        insideVertical: NONE_BORDER,
      },
    ),
    spacer(180),
  )

  // 4-col table matching Eventos preview (Pack / Servicio | Cant. | Valor Unit. | Subtotal)
  const colW = [5846, 1300, 1650, 1750]
  const itemRows: TableRow[] = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      children: ['Pack / Servicio', 'Cant.', 'Valor Unit.', 'Subtotal'].map((label, idx) =>
        dxaCell(
          colW[idx],
          [
            new Paragraph({
              alignment: idx >= 2 ? AlignmentType.RIGHT : idx === 1 ? AlignmentType.CENTER : AlignmentType.LEFT,
              children: [new TextRun({ text: label, bold: true, size: 19, color: earth })],
            }),
          ],
          {
            bgHex: 'FAF7F2',
            margins: { top: 90, bottom: 90, left: idx === 0 ? 60 : 80, right: idx === 3 ? 60 : 80 },
            borders: { ...NO_TABLE_BORDERS, bottom: solidBorder(earth, 12) },
          },
        ),
      ),
    }),
    ...quote.items.map((item) => {
      const rowBorder = { ...NO_TABLE_BORDERS, bottom: solidBorder('E5DDD1', 4) }
      return new TableRow({
        cantSplit: true,
        children: [
          dxaCell(
            colW[0],
            [
              new Paragraph({
                children: [
                  new TextRun({
                    text: item.descripcion || 'Servicio sin descripción',
                    size: 19,
                    color: item.descripcion ? darkEarth : 'A89A8C',
                  }),
                ],
              }),
            ],
            { bgHex: 'FAF7F2', margins: { top: 100, bottom: 100, left: 60, right: 80 }, borders: rowBorder },
          ),
          dxaCell(
            colW[1],
            [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: `${item.cantidad} ${item.unidad || 'un'}`, size: 19, color: '6B5B4E' })],
              }),
            ],
            { bgHex: 'FAF7F2', margins: { top: 100, bottom: 100, left: 80, right: 80 }, borders: rowBorder },
          ),
          dxaCell(
            colW[2],
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(item.valorUnitario), size: 19, color: '6B5B4E' })],
              }),
            ],
            { bgHex: 'FAF7F2', margins: { top: 100, bottom: 100, left: 80, right: 80 }, borders: rowBorder },
          ),
          dxaCell(
            colW[3],
            [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: formatCLP(calculateItemTotal(item)), bold: true, size: 19, color: darkEarth })],
              }),
            ],
            { bgHex: 'FAF7F2', margins: { top: 100, bottom: 100, left: 80, right: 60 }, borders: rowBorder },
          ),
        ],
      })
    }),
  ]

  nodes.push(fixedTable(colW, itemRows, NO_TABLE_BORDERS), spacer(200))

  // Bottom split: Left notes + bank box; Right white card with Abono & Saldo
  const leftNodes: (Paragraph | Table)[] = []
  if (quote.observaciones.trim()) {
    leftNodes.push(
      new Paragraph({
        spacing: { after: 30 },
        children: [new TextRun({ text: 'Detalles incluidos:', bold: true, size: 18, color: earth })],
      }),
      new Paragraph({
        spacing: { after: 120 },
        children: [new TextRun({ text: quote.observaciones, size: 18, color: '5C4B3C' })],
      }),
    )
  }
  if (m.hasBank) {
    leftNodes.push(
      buildBoxedNote(
        'Reserva mediante transferencia:',
        m.bankLine,
        darkEarth,
        'F3EDE4',
        'E2D7C8',
      ),
    )
  }

  const totColW = [2646, 2300]
  const totRows: TableRow[] = [
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Subtotal Neto', size: 18, color: '78685A' })] })], {
          bgHex: 'FFFFFF',
          margins: COMPACT_PAD,
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.neto), size: 18, color: darkEarth })] })],
          { bgHex: 'FFFFFF', margins: COMPACT_PAD },
        ),
      ],
    }),
  ]
  if (quote.incluirIva) {
    totRows.push(
      new TableRow({
        cantSplit: true,
        children: [
          dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'IVA (19%)', size: 18, color: '78685A' })] })], {
            bgHex: 'FFFFFF',
            margins: COMPACT_PAD,
          }),
          dxaCell(
            totColW[1],
            [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.iva), size: 18, color: darkEarth })] })],
            { bgHex: 'FFFFFF', margins: COMPACT_PAD },
          ),
        ],
      }),
    )
  }
  totRows.push(
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: 'Total Propuesta', bold: true, size: 22, color: darkEarth })] })], {
          bgHex: 'FFFFFF',
          margins: CELL_PAD,
          borders: { ...NO_TABLE_BORDERS, top: solidBorder('E5DDD1', 6) },
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.totals.total), bold: true, size: 22, color: darkEarth })] })],
          {
            bgHex: 'FFFFFF',
            margins: CELL_PAD,
            borders: { ...NO_TABLE_BORDERS, top: solidBorder('E5DDD1', 6) },
          },
        ),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: `Abono reserva (${m.abonoPct}%)`, bold: true, size: 18, color: earth })] })], {
          bgHex: 'F3EDE4',
          margins: COMPACT_PAD,
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.abonoMonto), bold: true, size: 18, color: earth })] })],
          { bgHex: 'F3EDE4', margins: COMPACT_PAD },
        ),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        dxaCell(totColW[0], [new Paragraph({ children: [new TextRun({ text: `Saldo (${100 - m.abonoPct}%)`, size: 18, color: '5C4B3C' })] })], {
          bgHex: 'FFFFFF',
          margins: COMPACT_PAD,
        }),
        dxaCell(
          totColW[1],
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: formatCLP(m.saldoMonto), size: 18, color: '5C4B3C' })] })],
          { bgHex: 'FFFFFF', margins: COMPACT_PAD },
        ),
      ],
    }),
  )

  const totalsCard = fixedTable(
    totColW,
    totRows,
    {
      top: solidBorder('DFD3C3', 6),
      bottom: solidBorder('DFD3C3', 6),
      left: solidBorder('DFD3C3', 6),
      right: solidBorder('DFD3C3', 6),
      insideHorizontal: NONE_BORDER,
      insideVertical: NONE_BORDER,
    },
    4946,
  )

  nodes.push(buildSplitBottom(5600, 4946, leftNodes, [totalsCard]))
  return nodes
}

export async function exportQuoteToWord(quote: QuoteData, business: BusinessConfig): Promise<void> {
  const model = buildQuoteExportModel(quote, business)

  let children: (Paragraph | Table)[]
  switch (quote.templateId) {
    case 'minimalista':
      children = buildMinimalistaDoc(quote, business, model)
      break
    case 'tecnico':
      children = buildTecnicoDoc(quote, business, model)
      break
    case 'industrial':
      children = buildIndustrialDoc(quote, business, model)
      break
    case 'eventos':
      children = buildEventosDoc(quote, business, model)
      break
    case 'clasica':
    default:
      children = buildClasicaDoc(quote, business, model)
      break
  }

  const doc = new Document({
    ...(model.spec.pageBgHex !== 'FFFFFF' ? { background: { color: model.spec.pageBgHex } } : {}),
    styles: {
      default: {
        document: {
          run: {
            font: model.spec.fontFamily,
            size: 20,
            color: '0F172A',
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: A4_WIDTH_DXA,
              height: A4_HEIGHT_DXA,
              orientation: PageOrientation.PORTRAIT,
            },
            margin: {
              top: PAGE_MARGIN_DXA,
              right: PAGE_MARGIN_DXA,
              bottom: PAGE_MARGIN_DXA,
              left: PAGE_MARGIN_DXA,
            },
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
