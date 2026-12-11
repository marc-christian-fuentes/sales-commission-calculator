export type Fmt = 'cur' | 'num' | 'num2' | 'pct' | 'int' | 'mult' | 'months' | 'date' | 'year'
const nf = (d: number) => new Intl.NumberFormat('en-US', { minimumFractionDigits: d, maximumFractionDigits: d })
const N0 = nf(0), N1 = nf(1), N2 = nf(2)
const paren = (v: number, s: string) => (v < 0 ? `(${s})` : s)
let SYM = '$'
export const SYMBOLS: Record<string, string> = { USD: '$', CAD: 'C$', EUR: '€', GBP: '£' }
export function setCurrency(c: string) { SYM = SYMBOLS[c] ?? '$' }

/** Banker formatting: negatives in brackets, zero as "–". */
export function fmt(v: number | string | null | undefined, f: Fmt): string {
  if (v === null || v === undefined || v === '') return ''
  if (typeof v === 'string') return v
  if (!Number.isFinite(v)) return f === 'months' ? 'n/m' : '–'
  const a = Math.abs(v)
  switch (f) {
    case 'cur': return Math.round(a) === 0 ? '–' : paren(v, SYM + N0.format(a))
    case 'num': return Math.round(a) === 0 ? '–' : paren(v, N0.format(a))
    case 'num2': return a < 0.005 ? '–' : paren(v, N2.format(a))
    case 'int': return Math.round(a) === 0 ? '–' : paren(v, N0.format(a))
    case 'pct': return a < 0.0005 ? '–' : paren(v, N1.format(a * 100) + '%')
    case 'mult': return a < 0.005 ? '–' : paren(v, N1.format(a) + 'x')
    case 'months': return v >= 999 ? 'n/m' : paren(v, N1.format(a) + ' mo')
    case 'year': return String(Math.round(v))
    default: return String(v)
  }
}
/** Compact money for KPI tiles and chart axes. */
export function money(v: number): string {
  const a = Math.abs(v), s = v < 0 ? '-' : ''
  if (a >= 1e9) return `${s}${SYM}${(a / 1e9).toFixed(2)}B`
  if (a >= 1e6) return `${s}${SYM}${(a / 1e6).toFixed(1)}M`
  if (a >= 1e3) return `${s}${SYM}${(a / 1e3).toFixed(0)}K`
  return `${s}${SYM}${a.toFixed(0)}`
}
export function parseInput(raw: string, f: Fmt): number | null {
  const t = raw.replace(/[$€£,\s]|C\$/g, '').replace(/^\((.*)\)$/, '-$1')
  if (t === '' || t === '-') return null
  const pct = t.endsWith('%')
  const n = Number(pct ? t.slice(0, -1) : t)
  if (!Number.isFinite(n)) return null
  return f === 'pct' ? n / 100 : n
}
export function editText(v: number | null | undefined, f: Fmt): string {
  if (v === null || v === undefined || !Number.isFinite(v)) return ''
  if (f === 'pct') return String(+(v * 100).toPrecision(10))
  return String(+v.toPrecision(12))
}
