// Sample data: the same fictional company and sales team as the SaaS operating model (Sample SaaS Co.).
// The 2026 new logos and the 2026 renewals use that model's customers; the rest of the deals are illustrative.
import { addMonthsIso } from './dates'
import type { Deal, Dispute, Inputs, Plan, Rep, Scenario, Spiff } from './types'
import { N_MONTHS } from './types'

let seed = 20261211
const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648 }
const pick = <T,>(a: readonly T[]) => a[Math.floor(rnd() * a.length)]

export function defaultPlans(): Plan[] {
  const base = { cap: null, payFreq: 'Monthly' as const, creditBasis: 'Year-1 ACV' as const, stepUpCredit: true, multiYearKicker: 0, prepayKicker: 0, clawbackMonths: 6, clawbackMethod: 'Full' as const, paidAtSigning: 1, capitalize: true }
  return [
    { ...base, id: 'P1', name: 'Account Executive', role: 'AE', ote: 240000, variablePct: 0.5, measures: [{ source: 'New ACV', weight: 1, quota: 800000 }],
      tiers: [{ from: 0, mult: 0.5 }, { from: 0.5, mult: 1 }, { from: 1, mult: 1.5 }, { from: 1.25, mult: 2 }], cap: 3, multiYearKicker: 0.01, prepayKicker: 0.02, clawbackMethod: 'Prorated', paidAtSigning: 0.7 },
    { ...base, id: 'P2', name: 'Sales Development Rep', role: 'SDR', ote: 95000, variablePct: 0.3, measures: [{ source: 'Meetings', weight: 0.5, quota: 144 }, { source: 'Sourced ACV', weight: 0.5, quota: 1200000 }],
      tiers: [{ from: 0, mult: 1 }, { from: 1, mult: 1.25 }], cap: 2, stepUpCredit: false, clawbackMonths: 3, capitalize: false },
    { ...base, id: 'P3', name: 'Account Manager', role: 'AM', ote: 170000, variablePct: 0.35, measures: [{ source: 'Expansion ACV', weight: 1, quota: 600000 }],
      tiers: [{ from: 0, mult: 1 }, { from: 1, mult: 1.5 }], payFreq: 'Quarterly', multiYearKicker: 0.01, paidAtSigning: 0.7 },
    { ...base, id: 'P4', name: 'Customer Success Manager', role: 'CSM', ote: 125000, variablePct: 0.2, measures: [{ source: 'Renewal ACV', weight: 1, quota: 1000000 }],
      tiers: [{ from: 0, mult: 0.5 }, { from: 0.9, mult: 1.5 }, { from: 1, mult: 1.25 }], cap: 1.5, payFreq: 'Quarterly', stepUpCredit: false, clawbackMonths: 3 },
    { ...base, id: 'P5', name: 'Sales Manager', role: 'Manager', ote: 380000, variablePct: 0.4, measures: [{ source: 'Team ACV', weight: 1, quota: 4500000 }],
      tiers: [{ from: 0, mult: 1 }, { from: 1, mult: 1.5 }], cap: 2.5, payFreq: 'Quarterly' },
  ]
}

const rep = (id: string, name: string, planId: string, region: string, start: string, p: Partial<Rep> = {}): Rep =>
  ({ id, name, planId, managerId: '', region, start, end: '', rampMonths: 0, quota1: null, quota2: null, ote: null, drawType: 'None', drawMonthly: 0, drawMonths: 0, ...p })

export function defaultReps(): Rep[] {
  return [
    rep('R01', 'J. Alvarez', 'P1', 'North America', '2023-03-01', { managerId: 'R14', quota1: 850000 }),
    rep('R02', 'P. Nakamura', 'P1', 'North America', '2024-01-01', { managerId: 'R14', quota1: 850000 }),
    rep('R03', 'R. Okafor', 'P1', 'North America', '2025-06-01', { managerId: 'R14', quota1: 800000 }),
    rep('R04', 'S. Lindqvist', 'P1', 'EMEA', '2024-04-01', { managerId: 'R14', quota1: 750000 }),
    rep('R05', 'M. Dubois', 'P1', 'EMEA', '2025-02-01', { managerId: 'R14', quota1: 700000 }),
    rep('R06', 'K. Tanaka', 'P1', 'APAC', '2025-09-01', { managerId: 'R14', quota1: 600000 }),
    rep('R07', 'D. Reyes', 'P1', 'North America', '2026-07-01', { managerId: 'R14', rampMonths: 3, drawType: 'Recoverable', drawMonthly: 6000, drawMonths: 3 }),
    rep('R08', 'L. Brennan', 'P2', 'North America', '2025-01-01', { managerId: 'R14' }),
    rep('R09', 'T. Osei', 'P2', 'EMEA', '2026-03-01', { managerId: 'R14', rampMonths: 2, drawType: 'Non-recoverable', drawMonthly: 2000, drawMonths: 2 }),
    rep('R10', 'N. Haddad', 'P3', 'North America', '2024-06-01'),
    rep('R11', 'A. Chen', 'P4', 'North America', '2022-01-01'),
    rep('R12', 'D. Moreau', 'P4', 'North America', '2022-01-01'),
    rep('R13', 'E. Novak', 'P4', 'EMEA', '2023-01-01'),
    rep('R14', 'C. Whitfield', 'P5', 'North America', '2023-01-01'),
  ]
}

// From the SaaS operating model sample: 2026 new logos (customer, rep, start, end, ARR)
const NEW_2026: [string, string, string, string, number][] = [
  ['Tessora Networks', 'R05', '2026-01-01', '2027-12-31', 159000], ['Praxity Capital', 'R06', '2026-01-01', '2026-12-31', 54000],
  ['Corven Labs', 'R01', '2026-05-01', '2027-04-30', 32000], ['Solar Networks', 'R04', '2026-06-01', '2027-05-31', 41000],
  ['Corvis Transit Authority', 'R06', '2026-08-01', '2029-07-31', 95000], ['Nimova Networks', 'R06', '2026-08-01', '2029-07-31', 202000],
  ['Talvex Wealth', 'R01', '2026-09-01', '2027-08-31', 128000], ['Talvex Energy', 'R06', '2026-10-01', '2029-09-30', 136000],
]
// 2026 renewals from the same sample (customer, CSM, contract end, ARR, renews?)
const RENEW_2026: [string, string, string, number, boolean][] = [
  ['Oberora Capital', 'R12', '2026-11-30', 129000, true], ['Nimar Medical Group', 'R11', '2026-02-28', 203000, true], ['Haleon Networks', 'R11', '2026-05-31', 141000, true],
  ['Oberen Systems', 'R12', '2026-07-31', 92000, true], ['Quorova Capital', 'R11', '2026-11-30', 95000, false], ['Quoreon Fabrication', 'R12', '2026-08-31', 98000, true],
  ['Halex Medical Group', 'R12', '2026-09-30', 37000, true], ['Halium Power', 'R11', '2026-11-30', 153000, true], ['Oberane Power', 'R11', '2026-06-30', 202000, true],
  ['Vantex County Services', 'R12', '2026-03-31', 30000, true], ['Oberen Health', 'R12', '2026-10-31', 35000, true], ['Tessova Power', 'R13', '2026-04-30', 128000, true],
  ['Tesseon Power', 'R13', '2026-11-30', 170000, true], ['Solora Energy', 'R13', '2026-02-28', 323000, true], ['Vantora Components', 'R13', '2026-08-31', 74000, true],
]
const EXISTING = ['Oberora Capital', 'Nimar Medical Group', 'Haleon Networks', 'Miris Industries', 'Vantova Fabrication', 'Nimar Retail Group', 'Lumen Health', 'Vantis Wealth', 'Ardity Health', 'Kinetity Networks', 'Ostrane Labs', 'Tesseon Power']
const SYL = ['Aster', 'Brevi', 'Caden', 'Delph', 'Elvo', 'Fenna', 'Galen', 'Helio', 'Istra', 'Juno', 'Kestr', 'Lyra', 'Morr', 'Norva', 'Orien', 'Pyxa', 'Quill', 'Rhen', 'Sable', 'Thal', 'Umbra', 'Veld', 'Wyre', 'Xeno', 'Yarr', 'Zeph']
const END = ['ix', 'ora', 'eon', 'ity', 'ant', 'ova', 'ium', 'ex']
const SUF = ['Analytics', 'Logistics', 'Health', 'Capital', 'Systems', 'Foods', 'Energy', 'Retail', 'Labs', 'Insurance', 'Media', 'Partners']
// Seasonality of closes Jan..Nov (Q4 heavier), and the attainment each AE lands on
const SEAS = [0.06, 0.07, 0.11, 0.07, 0.08, 0.11, 0.07, 0.08, 0.12, 0.1, 0.13]
const AE_TARGET: Record<string, number> = { R01: 1.18 * 850000, R02: 0.96 * 850000, R03: 1.42 * 800000, R04: 0.87 * 750000, R05: 0.64 * 700000, R06: 1.05 * 600000, R07: 210000 }
const iso = (m: number, d: number) => `2026-${String(m + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`
const monthPick = (minM = 0) => { for (;;) { let x = rnd() * 0.99, m = 0; while (m < 10 && x > SEAS[m]) { x -= SEAS[m]; m++ } if (m >= minM) return m } }
const termOf = (s: string, e: string) => { const [y1, m1] = [Number(s.slice(0, 4)), Number(s.slice(5, 7))], [y2, m2] = [Number(e.slice(0, 4)), Number(e.slice(5, 7))]; return (y2 - y1) * 12 + (m2 - m1) + 1 }

export function defaultDeals(): Deal[] {
  seed = 20261211
  const out: Deal[] = []
  const used = new Set<string>([...NEW_2026.map((x) => x[0]), ...EXISTING])
  const name = () => { let n = ''; do n = `${pick(SYL)}${pick(END)} ${pick(SUF)}`; while (used.has(n)); used.add(n); return n }
  const region: Record<string, string> = { R01: 'NA', R02: 'NA', R03: 'NA', R04: 'EMEA', R05: 'EMEA', R06: 'APAC', R07: 'NA' }
  const paid = (close: string) => (close >= '2026-11-01' ? '' : addMonthsIso(close, 1).slice(0, 8) + String(5 + Math.floor(rnd() * 20)).padStart(2, '0'))
  const add = (d: Omit<Deal, 'id'>) => out.push({ id: `D${String(out.length + 1).padStart(3, '0')}`, ...d })
  const sdrFor = (owner: string, close: string) => (rnd() < 0.5 ? (region[owner] === 'EMEA' && close >= '2026-04-01' ? 'R09' : 'R08') : '')
  // new logos from the SaaS model sample
  const booked: Record<string, number> = {}
  for (const [cust, owner, start, end, arr] of NEW_2026) {
    const term = Math.min(60, termOf(start, end)), close = start.slice(0, 8) + String(10 + Math.floor(rnd() * 15)).padStart(2, '0')
    const c = addMonthsIso(close, -1)
    add({ customer: cust, type: 'New', product: pick(['Platform', 'Platform + Analytics']), close: c, owner, splitRep: '', splitPct: 0, sdr: sdrFor(owner, c), acv: arr, termMonths: term, rampPct: 0, prepaid: rnd() < 0.25, paidDate: paid(c), cancelDate: '' })
    booked[owner] = (booked[owner] ?? 0) + arr
  }
  // illustrative new business to bring each AE to their 2026 attainment
  for (const owner of Object.keys(AE_TARGET)) {
    let left = AE_TARGET[owner] - (booked[owner] ?? 0)
    while (left > 20000) {
      let acv = Math.round((40 + rnd() * rnd() * 220) / 1) * 1000
      if (acv > left || left - acv < 30000) acv = Math.round(left / 1000) * 1000
      const m = monthPick(owner === 'R07' ? 7 : 0), c = iso(m, 3 + Math.floor(rnd() * 24))
      const term = pick([12, 12, 12, 24, 36])
      add({ customer: name(), type: 'New', product: pick(['Platform', 'Platform', 'Platform + Analytics']), close: c, owner, splitRep: '', splitPct: 0, sdr: sdrFor(owner, c), acv, termMonths: term, rampPct: term >= 24 && rnd() < 0.25 ? 0.2 : 0, prepaid: rnd() < 0.2, paidDate: paid(c), cancelDate: '' })
      left -= acv
    }
  }
  // splits, a cancellation inside the clawback window, one after it, and a deal never paid
  const find = (owner: string, pred: (d: Deal) => boolean) => out.find((d) => d.owner === owner && pred(d))!
  Object.assign(find('R07', (d) => d.close >= '2026-09-01'), { splitRep: 'R01', splitPct: 0.5, customer: 'Heliora Logistics' })
  Object.assign(find('R04', (d) => d.close >= '2026-06-01' && d.customer !== 'Solar Networks'), { splitRep: 'R05', splitPct: 0.3 })
  Object.assign(find('R03', (d) => d.close >= '2026-03-01' && d.close < '2026-06-01'), { cancelDate: '2026-08-14' })
  Object.assign(find('R02', (d) => d.close < '2026-04-01'), { cancelDate: '2026-10-20' })
  Object.assign(find('R05', (d) => d.close >= '2026-02-01' && d.close < '2026-06-01' && d.type === 'New' && d.customer !== 'Tessora Networks'), { paidDate: '' })
  // expansions for the account manager
  let exp = 0
  while (exp < 640000) {
    const acv = Math.min(640000 - exp + 5000, Math.round(30 + rnd() * 90) * 1000), m = monthPick(), c = iso(m, 2 + Math.floor(rnd() * 25))
    add({ customer: pick(EXISTING), type: 'Expansion', product: pick(['Analytics add-on', 'Analytics add-on', 'Platform']), close: c, owner: 'R10', splitRep: '', splitPct: 0, sdr: '', acv, termMonths: pick([12, 12, 24]), rampPct: 0, prepaid: false, paidDate: paid(c), cancelDate: '' })
    exp += acv
  }
  // renewals for the CSMs (5% uplift); one customer churns, so no renewal is booked
  for (const [cust, csm, end, arr, renews] of RENEW_2026) {
    if (!renews) continue
    const c = addMonthsIso(end, 0).slice(0, 8) + '0' + String(1 + Math.floor(rnd() * 8))
    add({ customer: cust, type: 'Renewal', product: 'Platform', close: c > end ? end : c, owner: csm, splitRep: '', splitPct: 0, sdr: '', acv: Math.round(arr * 1.05), termMonths: pick([12, 12, 24]), rampPct: 0, prepaid: false, paidDate: paid(end), cancelDate: '' })
  }
  return out.sort((a, b) => a.close.localeCompare(b.close)).map((d, i) => ({ ...d, id: `D${String(i + 1).padStart(3, '0')}` }))
}

export function renewalBook(csm: string) { return RENEW_2026.filter((r) => r[1] === csm).reduce((s, r) => s + r[3], 0) }

export function defaultInputs(): Inputs {
  const reps = defaultReps()
  for (const r of reps) if (r.planId === 'P4') r.quota1 = renewalBook(r.id)
  const deals = defaultDeals()
  const meetings: Record<string, number[]> = {}
  seed = 7
  for (const r of ['R08', 'R09']) meetings[r] = Array.from({ length: N_MONTHS }, (_, m) => (m >= 11 ? 0 : r === 'R09' && m < 2 ? 0 : Math.round((r === 'R09' && m < 4 ? 6 : 10) + rnd() * 6)))
  const spiffs: Spiff[] = [
    { id: 'S1', name: 'Analytics launch: new logos with Analytics', from: '2026-04-01', to: '2026-06-30', dealType: 'New', product: 'Platform + Analytics', minAcv: 0, minTermMonths: 0, amount: 1500, pctAcv: 0 },
    { id: 'S2', name: 'Q4 multi-year push', from: '2026-10-01', to: '2026-12-31', dealType: 'New', product: 'Any', minAcv: 50000, minTermMonths: 24, amount: 0, pctAcv: 0.01 },
  ]
  const d1 = deals.find((d) => d.splitRep === 'R05')
  const disputes: Dispute[] = [
    { id: 'Q1', repId: 'R04', dealId: d1?.id ?? '', raised: '2026-07-08', reason: 'Split agreed at 80/20, not 70/30', amount: 2400, status: 'Approved', resolved: '2026-07-20', resolution: 'Deal desk confirmed 80/20 in the approval thread. Adjustment paid.' },
    { id: 'Q2', repId: 'R02', dealId: deals.find((d) => d.owner === 'R02' && d.close > '2026-05-01')?.id ?? '', raised: '2026-08-12', reason: 'Expected the prepay kicker', amount: 1800, status: 'Rejected', resolved: '2026-08-19', resolution: 'Customer pays annually, not upfront. Plan section 4.2.' },
    { id: 'Q3', repId: 'R06', dealId: deals.find((d) => d.customer === 'Talvex Energy')?.id ?? '', raised: '2026-11-24', reason: 'Q4 multi-year SPIFF missing', amount: 1360, status: 'Open', resolved: '', resolution: '' },
  ]
  const scenarios: Scenario[] = [
    { id: 'X1', name: 'Steeper accelerators, uncapped', tiers: [{ from: 0, mult: 0.5 }, { from: 0.5, mult: 1 }, { from: 1, mult: 2 }, { from: 1.25, mult: 2.5 }], cap: null, multiYearKicker: 0.01, prepayKicker: 0.02 },
    { id: 'X2', name: 'Flat to quota, capped at 200%, no kickers', tiers: [{ from: 0, mult: 1 }, { from: 1, mult: 1.5 }], cap: 2, multiYearKicker: 0, prepayKicker: 0 },
  ]
  return {
    setup: { company: 'Sample SaaS Co.', firstFY: 2026, asOf: '2026-12-11', currency: 'USD', payLag: 1, payrollTaxPct: 0.0765, amortMonths: 48, renewalAmortMonths: 12, recoveryCap: 0.5, disputeDays: 30 },
    plans: defaultPlans(), reps, deals, spiffs, meetings, disputes, scenarios,
  }
}
