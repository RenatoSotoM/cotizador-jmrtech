import * as XLSX from 'xlsx'

export interface CellBorderSide {
  style: 'thin' | 'medium'
  color: string // 6-char RGB hex without #
}

export interface CellStyleSpec {
  fontName?: string
  fontSize?: number
  bold?: boolean
  italic?: boolean
  fontColor?: string // 6-char hex
  fillColor?: string // 6-char hex
  hAlign?: 'left' | 'center' | 'right'
  vAlign?: 'top' | 'center' | 'bottom'
  wrapText?: boolean
  numFmt?: string
  borderTop?: CellBorderSide
  borderBottom?: CellBorderSide
  borderLeft?: CellBorderSide
  borderRight?: CellBorderSide
}

interface FontEntry {
  key: string
  name: string
  size: number
  bold: boolean
  italic: boolean
  color: string
}

interface FillEntry {
  key: string
  color: string | null
}

interface BorderEntry {
  key: string
  top?: CellBorderSide
  bottom?: CellBorderSide
  left?: CellBorderSide
  right?: CellBorderSide
}

interface XfEntry {
  key: string
  numFmtId: number
  fontId: number
  fillId: number
  borderId: number
  hAlign?: string
  vAlign?: string
  wrapText: boolean
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

export class XlsxStyleRegistry {
  private fonts: FontEntry[] = []
  private fontMap = new Map<string, number>()

  private fills: FillEntry[] = [
    { key: 'none', color: null },
    { key: 'gray125', color: 'GRAY125' },
  ]
  private fillMap = new Map<string, number>([
    ['none', 0],
    ['gray125', 1],
  ])

  private borders: BorderEntry[] = [{ key: 'none' }]
  private borderMap = new Map<string, number>([['none', 0]])

  private numFmts: { id: number; code: string }[] = []
  private numFmtMap = new Map<string, number>()

  private xfs: XfEntry[] = []
  private xfMap = new Map<string, number>()

  private cellStyles = new Map<string, number>() // "r,c" -> xfId

  constructor(defaultFontName = 'Calibri') {
    // Index 0 default Normal style
    this.registerStyle({
      fontName: defaultFontName,
      fontSize: 10,
      fontColor: '0F172A',
      vAlign: 'center',
    })
  }

  private getFontId(name: string, size: number, bold: boolean, italic: boolean, color: string): number {
    const key = `${name}|${size}|${bold}|${italic}|${color}`
    const existing = this.fontMap.get(key)
    if (existing !== undefined) return existing
    const id = this.fonts.length
    this.fonts.push({ key, name, size, bold, italic, color })
    this.fontMap.set(key, id)
    return id
  }

  private getFillId(color?: string): number {
    if (!color) return 0
    const norm = color.replace('#', '').toUpperCase()
    const existing = this.fillMap.get(norm)
    if (existing !== undefined) return existing
    const id = this.fills.length
    this.fills.push({ key: norm, color: norm })
    this.fillMap.set(norm, id)
    return id
  }

  private getBorderId(
    top?: CellBorderSide,
    bottom?: CellBorderSide,
    left?: CellBorderSide,
    right?: CellBorderSide,
  ): number {
    if (!top && !bottom && !left && !right) return 0
    const s = (b?: CellBorderSide) => (b ? `${b.style}:${b.color.replace('#', '').toUpperCase()}` : '')
    const key = `${s(top)}|${s(bottom)}|${s(left)}|${s(right)}`
    const existing = this.borderMap.get(key)
    if (existing !== undefined) return existing
    const id = this.borders.length
    this.borders.push({ key, top, bottom, left, right })
    this.borderMap.set(key, id)
    return id
  }

  private getNumFmtId(code?: string): number {
    if (!code) return 0
    const existing = this.numFmtMap.get(code)
    if (existing !== undefined) return existing
    const id = 164 + this.numFmts.length
    this.numFmts.push({ id, code })
    this.numFmtMap.set(code, id)
    return id
  }

  registerStyle(spec: CellStyleSpec): number {
    const fontId = this.getFontId(
      spec.fontName ?? 'Calibri',
      spec.fontSize ?? 10,
      Boolean(spec.bold),
      Boolean(spec.italic),
      (spec.fontColor ?? '0F172A').replace('#', '').toUpperCase(),
    )
    const fillId = this.getFillId(spec.fillColor)
    const borderId = this.getBorderId(spec.borderTop, spec.borderBottom, spec.borderLeft, spec.borderRight)
    const numFmtId = this.getNumFmtId(spec.numFmt)
    const hAlign = spec.hAlign ?? ''
    const vAlign = spec.vAlign ?? 'center'
    const wrapText = Boolean(spec.wrapText)

    const key = `${numFmtId}|${fontId}|${fillId}|${borderId}|${hAlign}|${vAlign}|${wrapText}`
    const existing = this.xfMap.get(key)
    if (existing !== undefined) return existing
    const id = this.xfs.length
    this.xfs.push({ key, numFmtId, fontId, fillId, borderId, hAlign: spec.hAlign, vAlign, wrapText })
    this.xfMap.set(key, id)
    return id
  }

  setCellStyle(r: number, c: number, spec: CellStyleSpec): void {
    const xfId = this.registerStyle(spec)
    this.cellStyles.set(`${r},${c}`, xfId)
  }

  setRangeStyle(r1: number, c1: number, r2: number, c2: number, spec: CellStyleSpec): void {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        this.setCellStyle(r, c, {
          ...spec,
          borderTop: r === r1 ? spec.borderTop : undefined,
          borderBottom: r === r2 ? spec.borderBottom : undefined,
          borderLeft: c === c1 ? spec.borderLeft : undefined,
          borderRight: c === c2 ? spec.borderRight : undefined,
        })
      }
    }
  }

  getStyleIndex(r: number, c: number): number | undefined {
    return this.cellStyles.get(`${r},${c}`)
  }

  getAllStyledCells(): { r: number; c: number; s: number }[] {
    const out: { r: number; c: number; s: number }[] = []
    this.cellStyles.forEach((s, key) => {
      const [r, c] = key.split(',').map(Number)
      out.push({ r, c, s })
    })
    return out
  }

  buildStylesXml(): string {
    const numFmtsXml =
      this.numFmts.length > 0
        ? `<numFmts count="${this.numFmts.length}">${this.numFmts
            .map((nf) => `<numFmt numFmtId="${nf.id}" formatCode="${escapeXml(nf.code)}"/>`)
            .join('')}</numFmts>`
        : ''

    const fontsXml = `<fonts count="${this.fonts.length}">${this.fonts
      .map(
        (f) =>
          `<font>${f.bold ? '<b/>' : ''}${f.italic ? '<i/>' : ''}<sz val="${f.size}"/><color rgb="FF${f.color}"/><name val="${escapeXml(f.name)}"/></font>`,
      )
      .join('')}</fonts>`

    const fillsXml = `<fills count="${this.fills.length}">${this.fills
      .map((fl) => {
        if (fl.color === null) return '<fill><patternFill patternType="none"/></fill>'
        if (fl.color === 'GRAY125') return '<fill><patternFill patternType="gray125"/></fill>'
        return `<fill><patternFill patternType="solid"><fgColor rgb="FF${fl.color}"/><bgColor indexed="64"/></patternFill></fill>`
      })
      .join('')}</fills>`

    const renderSide = (tag: string, side?: CellBorderSide) =>
      side
        ? `<${tag} style="${side.style}"><color rgb="FF${side.color.replace('#', '').toUpperCase()}"/></${tag}>`
        : `<${tag}/>`

    const bordersXml = `<borders count="${this.borders.length}">${this.borders
      .map(
        (b) =>
          `<border>${renderSide('left', b.left)}${renderSide('right', b.right)}${renderSide('top', b.top)}${renderSide('bottom', b.bottom)}<diagonal/></border>`,
      )
      .join('')}</borders>`

    const xfsXml = `<cellXfs count="${this.xfs.length}">${this.xfs
      .map((xf) => {
        const attrs = [
          `numFmtId="${xf.numFmtId}"`,
          `fontId="${xf.fontId}"`,
          `fillId="${xf.fillId}"`,
          `borderId="${xf.borderId}"`,
          'xfId="0"',
          xf.numFmtId > 0 ? 'applyNumberFormat="1"' : '',
          'applyFont="1"',
          xf.fillId > 0 ? 'applyFill="1"' : '',
          xf.borderId > 0 ? 'applyBorder="1"' : '',
          'applyAlignment="1"',
        ]
          .filter(Boolean)
          .join(' ')
        const alignAttrs = [
          xf.hAlign ? `horizontal="${xf.hAlign}"` : '',
          xf.vAlign ? `vertical="${xf.vAlign}"` : '',
          xf.wrapText ? 'wrapText="1"' : '',
        ]
          .filter(Boolean)
          .join(' ')
        return `<xf ${attrs}><alignment ${alignAttrs}/></xf>`
      })
      .join('')}</cellXfs>`

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${numFmtsXml}${fontsXml}${fillsXml}${bordersXml}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${xfsXml}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleMedium4"/></styleSheet>`
  }
}

export interface PrintConfig {
  sheetName: string
  lastRowIndex: number // 0-based
  lastColIndex: number // 0-based
  repeatHeaderRow1Based?: number // e.g., 14 for row 14
  orientation?: 'portrait' | 'landscape'
}

export function applyStylesAndA4PrintSetup(
  wb: XLSX.WorkBook,
  registry: XlsxStyleRegistry,
  printConfig: PrintConfig,
): Uint8Array {
  const cfbApi = XLSX.CFB ?? (XLSX as unknown as { default?: { CFB?: typeof XLSX.CFB } }).default?.CFB
  if (!cfbApi) {
    throw new Error('No se pudo acceder al motor CFB de XLSX.')
  }

  const rawBuffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer
  const cfb = cfbApi.read(new Uint8Array(rawBuffer), { type: 'array' })

  const utf8Dec = new TextDecoder('utf-8')
  const utf8Enc = new TextEncoder()

  // 1. Replace xl/styles.xml
  const stylesEntry = cfbApi.find(cfb, '/xl/styles.xml')
  if (stylesEntry) {
    stylesEntry.content = utf8Enc.encode(registry.buildStylesXml())
  }

  // 2. Patch xl/worksheets/sheet1.xml (styles on cells, sheetPr fitToPage, pageMargins, pageSetup A4)
  const sheetEntry = cfbApi.find(cfb, '/xl/worksheets/sheet1.xml')
  if (sheetEntry) {
    let xml = utf8Dec.decode(new Uint8Array(sheetEntry.content as Uint8Array))

    // Inject <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr> right after <worksheet ...>
    xml = xml.replace(
      /(<worksheet[^>]*>)/,
      '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>',
    )

    // Ensure every styled cell exists and has the right s="..." attribute
    // Group styled cells by row
    const byRow = new Map<number, Map<number, number>>()
    registry.getAllStyledCells().forEach(({ r, c, s }) => {
      let rowMap = byRow.get(r)
      if (!rowMap) {
        rowMap = new Map<number, number>()
        byRow.set(r, rowMap)
      }
      rowMap.set(c, s)
    })

    // Replace existing cells' s attribute or insert missing styled empty cells inside <row ...>...</row> or <row .../>
    xml = xml.replace(/<row r="(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, (_full, rowNumStr, rowAttrs, rowBody = '') => {
      const r0 = Number(rowNumStr) - 1
      const rowMap = byRow.get(r0)
      if (!rowMap) return `<row r="${rowNumStr}"${rowAttrs}>${rowBody}</row>`

      const existingCells = new Map<number, string>()
      const cellRegex = /<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g
      let match: RegExpExecArray | null
      while ((match = cellRegex.exec(rowBody)) !== null) {
        const ref = match[1]
        const colIdx = XLSX.utils.decode_cell(ref).c
        const sVal = rowMap.get(colIdx)
        let attrs = match[2].replace(/\s*s="\d+"/, '')
        if (sVal !== undefined) {
          attrs = `${attrs} s="${sVal}"`
        }
        const rebuilt =
          match[3] !== undefined ? `<c r="${ref}"${attrs}>${match[3]}</c>` : `<c r="${ref}"${attrs}/>`
        existingCells.set(colIdx, rebuilt)
      }

      // Add missing empty cells that carry borders/fills (e.g. merged cells)
      rowMap.forEach((sVal, colIdx) => {
        if (!existingCells.has(colIdx)) {
          const ref = XLSX.utils.encode_cell({ r: r0, c: colIdx })
          existingCells.set(colIdx, `<c r="${ref}" s="${sVal}"/>`)
        }
      })

      const sortedCols = Array.from(existingCells.keys()).sort((a, b) => a - b)
      const nextBody = sortedCols.map((c) => existingCells.get(c)!).join('')
      return `<row r="${rowNumStr}"${rowAttrs}>${nextBody}</row>`
    })

    // Remove any existing pageMargins/pageSetup and insert A4 setup BEFORE <ignoredErrors> (or </worksheet>)
    xml = xml.replace(/<pageMargins[^>]*\/>/g, '').replace(/<pageSetup[^>]*\/>/g, '')
    const orient = printConfig.orientation ?? 'portrait'
    const printXml =
      `<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>` +
      `<pageSetup paperSize="9" orientation="${orient}" fitToWidth="1" fitToHeight="0"/>`
    if (xml.includes('<ignoredErrors>')) {
      xml = xml.replace('<ignoredErrors>', `${printXml}<ignoredErrors>`)
    } else {
      xml = xml.replace('</worksheet>', `${printXml}</worksheet>`)
    }

    sheetEntry.content = utf8Enc.encode(xml)
  }

  // 3. Patch xl/workbook.xml to add Print_Area & Print_Titles
  const wbEntry = cfbApi.find(cfb, '/xl/workbook.xml')
  if (wbEntry) {
    let wbXml = utf8Dec.decode(new Uint8Array(wbEntry.content as Uint8Array))
    const endColLetter = XLSX.utils.encode_col(printConfig.lastColIndex)
    const endRowNum = printConfig.lastRowIndex + 1
    const safeSheet = `'${printConfig.sheetName.replace(/'/g, "''")}'`
    const printArea = `${safeSheet}!$A$1:$${endColLetter}$${endRowNum}`
    const printTitles = printConfig.repeatHeaderRow1Based
      ? `<definedName name="_xlnm.Print_Titles" localSheetId="0">${safeSheet}!$${printConfig.repeatHeaderRow1Based}:$${printConfig.repeatHeaderRow1Based}</definedName>`
      : ''

    const definedNamesXml = `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">${printArea}</definedName>${printTitles}</definedNames>`
    if (wbXml.includes('<definedNames>')) {
      wbXml = wbXml.replace(/<definedNames>[\s\S]*?<\/definedNames>/, definedNamesXml)
    } else {
      wbXml = wbXml.replace('</workbook>', `${definedNamesXml}</workbook>`)
    }
    wbEntry.content = utf8Enc.encode(wbXml)
  }

  return cfbApi.write(cfb, { type: 'array', fileType: 'zip' }) as Uint8Array
}
