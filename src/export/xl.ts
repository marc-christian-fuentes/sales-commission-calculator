// Small layer over exceljs for banker-style sheets (rules in the shared Excel style: navy/gold, Arial 10, inputs blue on yellow).
// Monthly sheets share one timeline: columns B-G are labels and attributes, H onward = months 1..N.
// Header rows: 5 period #, 6 fiscal year, 7 month ending (navy band), 8 Actual / Forecast. Content starts at row 10.
import type ExcelJS from 'exceljs'

export const MCOL = 8           // H: first month
export const R_PER = 5, R_FY = 6, R_DATE = 7, R_STAT = 8
export const FIRST = 10

export function L(n: number): string { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26) } return s }
export const q = (name: string) => `'${name.replace(/'/g, "''")}'`

export const NAVY = 'FF0B2545', GOLD = 'FFA8854A', INPUT_FILL = 'FFFFF2CC', BLUE = 'FF0000FF', GREY = 'FF64748B', SECTION_FILL = 'FFE9EDF3', ACT_FILL = 'FFE3EFE6', ACT_EDGE = 'FF1E6B3A', LINK = 'FF006100'
export const F = {
  num: '#,##0_);(#,##0);"–"_);@_)',
  num2: '#,##0.00_);(#,##0.00);"–"_);@_)',
  pct: '0.0%_);(0.0%);"–"_);@_)',
  date: 'mmm-yy',
  dateLong: 'd-mmm-yy',
  mult: '0.00"x"_);(0.00"x");"–"_)',
  int: '0_);(0);"–"_)',
  idx: '0',
  text: '@',
}
export type Fmt = keyof typeof F
export type Val = string | number | boolean | null | undefined | { f: string }
export type Style = 'calc' | 'input' | 'total' | 'sub' | 'key' | 'link' | 'muted' | 'title' | 'subtitle' | 'label' | 'head'

export function applyStyle(cell: ExcelJS.Cell, style?: Style) {
  const base = { name: 'Arial', size: 10 }
  switch (style) {
    case 'input': cell.font = { ...base, color: { argb: BLUE } }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: INPUT_FILL } }; break
    case 'total': cell.font = { ...base, bold: true }; cell.border = { top: { style: 'thin', color: { argb: NAVY } } }; break
    case 'key': cell.font = { ...base, bold: true, color: { argb: NAVY } }; cell.border = { top: { style: 'thin', color: { argb: NAVY } }, bottom: { style: 'double', color: { argb: NAVY } } }; break
    case 'sub': cell.font = { ...base, bold: true }; break
    case 'link': cell.font = { ...base, color: { argb: LINK } }; break
    case 'muted': cell.font = { ...base, size: 9, italic: true, color: { argb: GREY } }; break
    case 'title': cell.font = { name: 'Georgia', size: 14, bold: true, color: { argb: NAVY } }; break
    case 'subtitle': cell.font = { name: 'Arial', size: 9, italic: true, color: { argb: GREY } }; break
    case 'head': cell.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FFFFFFFF' } }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; cell.border = { bottom: { style: 'medium', color: { argb: GOLD } } }; break
    default: cell.font = base
  }
}

export interface RowOpts {
  fmt?: Fmt; style?: Style; indent?: number; note?: string
  attrs?: Val[]; attrFmt?: (Fmt | null)[]; attrStyle?: (Style | null)[]
  month?: (X: string, m: number) => Val      // X = this month's column letter; m = 0-based month
  monthStyle?: Style
}

export class Sheet {
  r = FIRST
  ws: ExcelJS.Worksheet
  constructor(public b: Book, public name: string, public monthly: boolean) { this.ws = b.wb.getWorksheet(name)! }
  get ref() { return q(this.name) }
  abs(col: string, row: number) { return `${this.ref}!$${col}$${row}` }
  /** Whole month range of a row, absolute, for use from other sheets. */
  rng(row: number) { return `${this.ref}!$${L(MCOL)}$${row}:$${L(MCOL + this.b.N - 1)}$${row}` }
  get lastCol() { return this.monthly ? MCOL + this.b.N - 1 : Math.max(this.ws.columnCount, 6) }

  set(r: number, c: number, v: Val, fmt?: Fmt, style?: Style) {
    const cell = this.ws.getCell(r, c)
    if (v === null || v === undefined) cell.value = null
    else if (typeof v === 'object') cell.value = { formula: v.f.replace(/^=/, '') } as ExcelJS.CellFormulaValue
    else cell.value = v as ExcelJS.CellValue
    if (fmt) cell.numFmt = F[fmt]
    applyStyle(cell, style)
    return cell
  }

  /** Banker section band: a 6pt spacer row, then a bold navy label on a light band with a thin navy rule. */
  section(title: string, width?: number) {
    this.ws.getRow(this.r).height = 6
    this.r++
    const c = this.set(this.r, 2, title, undefined, 'label')
    const last = width ?? this.lastCol
    for (let i = 2; i <= last; i++) {
      const x = this.ws.getCell(this.r, i)
      x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SECTION_FILL } }
      x.border = { bottom: { style: 'thin', color: { argb: NAVY } } }
    }
    c.font = { name: 'Arial', size: 10, bold: true, color: { argb: NAVY } }
    c.alignment = { vertical: 'middle' }
    this.ws.getRow(this.r).height = 18
    this.r++
    return this.r - 1
  }

  /** Navy header band over columns starting at col (default C). */
  heads(heads: string[], col = 3, label?: string) {
    if (label !== undefined) { this.set(this.r, 2, label, undefined, 'head') }
    heads.forEach((h, i) => {
      const c = this.set(this.r, col + i, h, undefined, 'head')
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
    })
    this.ws.getRow(this.r).height = heads.some((h) => h.length > 13) ? 26 : 20
    return this.r++
  }

  row(label: string, o: RowOpts = {}): number {
    const r = this.r++
    const style = o.style ?? 'calc'
    const lc = this.set(r, 2, label, undefined, 'label')
    if (o.indent) lc.alignment = { indent: o.indent }
    if (style === 'total' || style === 'key') lc.font = { name: 'Arial', size: 10, bold: true, color: { argb: NAVY } }
    if (style === 'muted') lc.font = { name: 'Arial', size: 9, italic: true, color: { argb: GREY } }
    ;(o.attrs ?? []).forEach((v, i) => {
      if (v === undefined) return
      this.set(r, 3 + i, v, o.attrFmt?.[i] ?? undefined, o.attrStyle?.[i] ?? (style === 'total' || style === 'key' ? style : 'calc'))
    })
    if (this.monthly && o.month) {
      for (let m = 0; m < this.b.N; m++) {
        const X = L(MCOL + m)
        this.set(r, MCOL + m, o.month(X, m), o.fmt ?? 'num', o.monthStyle ?? style)
      }
    }
    if (o.note) { const c = this.ws.getCell(r, 2); c.note = o.note }
    return r
  }

  blank(n = 1) { for (let i = 0; i < n; i++) this.ws.getRow(this.r + i).height = 8; this.r += n }
  /** Grey italic note line under a block. */
  note(text: string) { const c = this.set(this.r, 2, text, undefined, 'muted'); c.alignment = { wrapText: false }; return this.r++ }
}

export class Book {
  sheets = new Map<string, Sheet>()
  constructor(public wb: ExcelJS.Workbook, public N: number, public company: string) {}

  add(name: string, title: string, subtitle: string, monthly: boolean, tab?: string): Sheet {
    const ws = this.wb.addWorksheet(name, { views: [{ showGridLines: false }], properties: { tabColor: tab ? { argb: tab } : undefined } })
    const s = new Sheet(this, name, monthly)
    this.sheets.set(name, s)
    ws.properties.defaultRowHeight = 15
    ws.getColumn(1).width = 2
    ws.getColumn(2).width = 40
    s.set(2, 2, title, undefined, 'title')
    ws.getRow(2).height = 22
    s.set(3, 2, `${this.company} · ${subtitle}`, undefined, 'subtitle')
    if (monthly) this.timeline(s)
    return s
  }

  timeline(s: Sheet) {
    const ws = s.ws
    const hdr = (r: number, label: string) => { const c = s.set(r, 2, label); c.font = { name: 'Arial', size: 8, color: { argb: GREY } } }
    hdr(R_PER, 'Period #'); hdr(R_FY, 'Fiscal year'); hdr(R_DATE, 'Month ending'); hdr(R_STAT, 'Actual / Forecast')
    for (let m = 0; m < this.N; m++) {
      const c = MCOL + m, X = L(c)
      s.set(R_PER, c, m === 0 ? 1 : { f: `${L(c - 1)}${R_PER}+1` }, 'int')
      s.set(R_FY, c, { f: `FirstFY+INT((${X}${R_PER}-1)/12)` }, 'idx')
      s.set(R_DATE, c, { f: `EOMONTH(ModelStart,${X}${R_PER}-1)` }, 'date')
      s.set(R_STAT, c, { f: `IF(${X}${R_PER}-1<=AsOfIdx,"Actual","Forecast")` })
      ws.getColumn(c).width = 11
    }
    for (const r of [R_PER, R_FY, R_STAT]) for (let c = MCOL; c < MCOL + this.N; c++) { const cell = ws.getCell(r, c); cell.font = { name: 'Arial', size: 8, color: { argb: GREY } }; cell.alignment = { horizontal: 'right' } }
    for (let c = 2; c < MCOL + this.N; c++) {
      const cell = ws.getCell(R_DATE, c)
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }
      cell.font = { name: 'Arial', size: 9, bold: true, color: { argb: 'FFFFFFFF' } }
      cell.border = { bottom: { style: 'medium', color: { argb: GOLD } } }
      if (c >= MCOL) cell.alignment = { horizontal: 'right' }
    }
    ws.addConditionalFormatting({ ref: `${L(MCOL)}${R_STAT}:${L(MCOL + this.N - 1)}${R_STAT}`, rules: [{ type: 'expression', priority: 1, formulae: [`${L(MCOL)}${R_STAT}="Actual"`], style: { font: { color: { argb: ACT_EDGE }, bold: true } } }] })
  }

  name(name: string, ref: string) { this.wb.definedNames.add(ref, name) }
}

/** Colour key on row 4 (every tab except Cover). */
export function addKey(s: Sheet, extra: ('link' | 'actual')[] = []) {
  const items: [string, Style | 'act' | 'fc'][] = [['Input', 'input'], ['Formula', 'calc'], ...(extra.includes('link') ? [['Link', 'link'] as [string, Style]] : []), ['Key total', 'key'], ...(extra.includes('actual') ? [['Actual', 'act'] as [string, 'act'], ['Forecast', 'fc'] as [string, 'fc']] : [])]
  const k = s.set(4, 2, 'Key:', undefined, 'muted'); k.font = { name: 'Arial', size: 8, italic: true, color: { argb: GREY } }; k.alignment = { horizontal: 'right' }
  items.forEach(([label, st], i) => {
    const c = s.ws.getCell(4, 3 + i)
    c.value = label
    if (st === 'act') { c.font = { name: 'Arial', size: 8 }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ACT_FILL } } }
    else if (st === 'fc') c.font = { name: 'Arial', size: 8, color: { argb: GREY } }
    else { applyStyle(c, st as Style); c.font = { ...(c.font ?? {}), size: 8 } }
    c.alignment = { horizontal: 'center' }
    c.border = { ...(c.border ?? {}), left: { style: 'thin', color: { argb: 'FFDCE1E8' } }, right: { style: 'thin', color: { argb: 'FFDCE1E8' } }, top: c.border?.top ?? { style: 'thin', color: { argb: 'FFDCE1E8' } }, bottom: c.border?.bottom ?? { style: 'thin', color: { argb: 'FFDCE1E8' } } }
  })
}

/** Shade actual (closed) months green, with a green rule after the last actual month. */
export function shadeActuals(s: Sheet, fromRow: number, toRow: number) {
  if (toRow < fromRow) return
  const a = L(MCOL), z = L(MCOL + s.b.N - 1)
  s.ws.addConditionalFormatting({ ref: `${a}${fromRow}:${z}${toRow}`, rules: [
    { type: 'expression', priority: 2, formulae: [`${a}$${R_PER}-1=AsOfIdx`], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: ACT_FILL } }, border: { right: { style: 'medium', color: { argb: ACT_EDGE } } } } },
    { type: 'expression', priority: 3, formulae: [`${a}$${R_PER}-1<AsOfIdx`], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: ACT_FILL } } } },
  ] })
}
