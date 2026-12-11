// Link with the SaaS operating model: import its "Bookings by rep" CSV as deals, and export the monthly
// commission schedule (expense, cash, deferred commissions, accrual) for the operating model to pick up.
import { monthEndIso } from './dates'
import type { Model } from './engine'
import { DEAL_TYPES, type Deal, type DealType, type Inputs } from './types'

export const BOOKINGS_HEADERS = ['Customer', 'Type', 'Rep', 'Close date', 'ACV', 'Term months', 'Split rep', 'Split %', 'SDR', 'Prepaid', 'Paid date', 'Cancelled', 'Product'] as const

export function parseCsv(text: string): string[][] {
  const rows: string[][] = []
  let row: string[] = [], cell = '', q = false
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++ } else q = false } else cell += c; continue }
    if (c === '"') q = true
    else if (c === ',') { row.push(cell); cell = '' }
    else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = '' }
    else cell += c
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row) }
  return rows.filter((r) => r.some((x) => x.trim() !== ''))
}
const csvCell = (v: string | number) => { const s = String(v); return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s }
export const toCsv = (rows: (string | number)[][]) => rows.map((r) => r.map(csvCell).join(',')).join('\n') + '\n'

const normDate = (s: string) => {
  const t = s.trim()
  if (!t) return ''
  if (/^\d{4}-\d{2}-\d{2}/.test(t)) return t.slice(0, 10)
  const m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/)
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`
  const d = new Date(t)
  return Number.isNaN(d.getTime()) ? '' : d.toISOString().slice(0, 10)
}
const num = (s: string) => { const n = Number(String(s).replace(/[$,%\s]/g, '')); return Number.isFinite(n) ? n : 0 }

export interface ImportResult { deals: Deal[]; problems: string[] }
/** Read a bookings CSV (from the SaaS operating model or typed by hand) into deals, matching reps by name or ID. */
export function importBookings(inp: Inputs, text: string): ImportResult {
  const rows = parseCsv(text)
  const problems: string[] = []
  if (rows.length < 2) return { deals: [], problems: ['The file has no rows under the header.'] }
  const head = rows[0].map((h) => h.trim().toLowerCase())
  const col = (name: string) => head.indexOf(name.toLowerCase())
  for (const req of ['Customer', 'Type', 'Rep', 'Close date', 'ACV']) if (col(req) < 0) problems.push(`Missing column "${req}".`)
  if (problems.length) return { deals: [], problems }
  const repId = (s: string) => {
    const t = s.trim(); if (!t) return ''
    const r = inp.reps.find((x) => x.id.toLowerCase() === t.toLowerCase() || x.name.toLowerCase() === t.toLowerCase())
    return r?.id ?? null
  }
  const get = (r: string[], name: string) => { const i = col(name); return i >= 0 ? (r[i] ?? '').trim() : '' }
  const deals: Deal[] = []
  rows.slice(1).forEach((r, i) => {
    const line = i + 2
    const type = DEAL_TYPES.find((t) => t.toLowerCase() === get(r, 'Type').toLowerCase()) as DealType | undefined
    const owner = repId(get(r, 'Rep')), split = repId(get(r, 'Split rep')), sdr = repId(get(r, 'SDR'))
    const close = normDate(get(r, 'Close date'))
    if (!type) { problems.push(`Row ${line}: type must be New, Expansion or Renewal.`); return }
    if (owner === null || !owner) { problems.push(`Row ${line}: rep "${get(r, 'Rep')}" is not on the roster.`); return }
    if (!close) { problems.push(`Row ${line}: close date is not a date.`); return }
    if (split === null) problems.push(`Row ${line}: split rep "${get(r, 'Split rep')}" is not on the roster; split ignored.`)
    if (sdr === null) problems.push(`Row ${line}: SDR "${get(r, 'SDR')}" is not on the roster; ignored.`)
    const sp = num(get(r, 'Split %'))
    deals.push({
      id: '', customer: get(r, 'Customer') || `Imported ${line}`, type, product: get(r, 'Product') || 'Platform', close, owner,
      splitRep: split || '', splitPct: split ? (sp > 1 ? sp / 100 : sp) : 0, sdr: sdr || '',
      acv: num(get(r, 'ACV')), termMonths: num(get(r, 'Term months')) || 12, rampPct: 0, prepaid: /^(y|yes|true|1)$/i.test(get(r, 'Prepaid')),
      paidDate: normDate(get(r, 'Paid date')), cancelDate: normDate(get(r, 'Cancelled')),
    })
  })
  return { deals, problems }
}

export function renumber(deals: Deal[]): Deal[] {
  return [...deals].sort((a, b) => a.close.localeCompare(b.close)).map((d, i) => ({ ...d, id: `D${String(i + 1).padStart(3, '0')}` }))
}

export function bookingsTemplate(inp: Inputs) {
  const name = (id: string) => inp.reps.find((r) => r.id === id)?.name ?? id
  return toCsv([[...BOOKINGS_HEADERS], ...inp.deals.slice(0, 5).map((d) => [d.customer, d.type, name(d.owner), d.close, d.acv, d.termMonths, d.splitRep ? name(d.splitRep) : '', d.splitPct ? d.splitPct * 100 : '', d.sdr ? name(d.sdr) : '', d.prepaid ? 'Yes' : 'No', d.paidDate, d.cancelDate, d.product])])
}

/** Monthly commission schedule for the SaaS operating model (one row per month). */
export function commissionSchedule(m: Model) {
  const r2 = (v: number) => Math.round(v * 100) / 100
  const rows: (string | number)[][] = [['Month', 'Commission expense', 'Commissions paid', 'Capitalized', 'Amortization', 'Deferred commissions (closing)', 'Accrued commissions (closing)']]
  for (let i = 0; i < m.N; i++) rows.push([monthEndIso(i, m.firstFY).slice(0, 7), r2(m.co.expense[i]), r2(m.co.cash[i]), r2(m.co.capA[i] + m.co.capB[i]), r2(m.co.amort[i] + m.co.writeoffs[i]), r2(m.co.assetClose[i]), r2(m.co.accrued[i])])
  return toCsv(rows)
}
