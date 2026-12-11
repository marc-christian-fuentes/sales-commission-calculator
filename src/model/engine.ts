// Commission engine. Same logic as the Excel workbook (src/export/buildModel.ts), step for step:
// 1. Credit ledger: every deal becomes up to 11 credit lines (owner, split partner, SDR, managers, ramp step-ups).
// 2. Each rep's measures: cumulative credit vs prorated quota -> attainment -> payout curve -> earned this month.
// 3. Kickers, SPIFFs, approved disputes; payout staging (hold until paid), clawbacks, draws, pay frequency and lag.
// 4. ASC 340-40: capitalize, amortize, write off on cancellation; commission expense vs cash paid.
import { idxOf, NEVER, monthEndIso, monthStartIso, ymOf } from './dates'
import { N_MONTHS, SOURCE_CATS, type Category, type Deal, type Inputs, type Plan, type Rep, type Tier } from './types'

export const SLOT_NAMES = ['Owner', 'Split', 'SDR', 'Manager (owner)', 'Manager (split)', 'Step-up yr 2', 'Step-up yr 3', 'Step-up yr 4', 'Split step-up yr 2', 'Split step-up yr 3', 'Split step-up yr 4'] as const
export const SLOTS = SLOT_NAMES.length

export interface Line {
  deal: Deal; dealIdx: number; slot: number; rep: string; cat: Category | ''; idx: number
  share: number; credit: number; extras: number; kicker: number; spiff: number; base: number
  hold: number; releaseIdx: number; failIdx: number; forfeit: number; clawback: number; clawIdx: number
  capFamily: '' | 'A' | 'B'; woIdx: number; writeoff: number; life: number
}

export interface MeasureCalc {
  source: string; weight: number; quota: number; qFY: number[]; tpFY: number[]
  credit: number[]; cum: number[]; att: number[]; payF: number[]; earnedCum: number[]; earned: number[]; f1: number; rate: number
}
export interface RepCalc {
  rep: Rep; plan: Plan; tv: number; ote: number
  emp: number[]; ramp: number[]; factor: number[]
  measures: MeasureCalc[]
  extras: number[]; disputes: number[]; gross: number[]
  holds: number[]; releases: number[]; forfeits: number[]; clawbacks: number[]
  eligible: number[]; earnedNet: number[]; flag: number[]; acc: number[]; payable: number[]
  active: number[]; topUp: number[]; capacity: number[]; recCb: number[]; cbBal: number[]; recDraw: number[]; dbBal: number[]
  statement: number[]; cash: number[]
  capA: number[]; capB: number[]
}
export interface Model {
  N: number; firstFY: number
  lines: Line[]
  reps: RepCalc[]
  byId: Map<string, RepCalc>
  co: {
    gross: number[]; capA: number[]; capB: number[]; expensed: number[]; amort: number[]; reduce: number[]; writeoffs: number[]
    clawbacks: number[]; forfeits: number[]; topUpNR: number[]; expense: number[]; cash: number[]
    assetOpen: number[]; assetClose: number[]; accrued: number[]; accruedCheck: number[]; statement: number[]; holdsOut: number[]
  }
  checks: { name: string; ok: boolean; detail: string }[]
}

const z = (n = N_MONTHS) => new Array<number>(n).fill(0)
export const planOf = (inp: Inputs, rep: Rep | undefined) => inp.plans.find((p) => p.id === rep?.planId)

/** Payout curve: share of the plan's payout at attainment a, before normalising so 100% attainment pays 100% of target. */
export function curve(a: number, tiers: Tier[], cap: number | null): number {
  const x = cap !== null && cap > 0 ? Math.min(a, cap) : a
  let f = 0
  for (let i = 0; i < tiers.length; i++) {
    const lo = tiers[i].from, hi = i + 1 < tiers.length ? tiers[i + 1].from : 99
    if (x > lo) f += tiers[i].mult * (Math.min(x, hi) - lo)
  }
  return f
}
export const payoutAt = (a: number, p: Pick<Plan, 'tiers' | 'cap'>) => { const f1 = curve(1, p.tiers, p.cap); return f1 > 0 ? curve(a, p.tiers, p.cap) / f1 : 0 }

const years = (d: Deal) => Math.max(1, d.termMonths) / 12
/** Credit value under a plan's credit basis (contracts up to 5 years). */
export function basisValue(d: Deal, basis: Plan['creditBasis']): number {
  const T = years(d), r = d.rampPct
  let tcv = 0
  for (let k = 0; k < 5; k++) tcv += d.acv * Math.pow(1 + r, k) * Math.min(1, Math.max(0, T - k))
  if (basis === 'TCV') return tcv
  if (basis === 'Average ACV') return tcv / T
  return d.acv
}
export const repTV = (rep: Rep, plan: Plan) => (rep.ote ?? plan.ote) * plan.variablePct
export const repQuota = (rep: Rep, plan: Plan, j: number) => (j === 0 ? rep.quota1 : rep.quota2) ?? plan.measures[j]?.quota ?? 0
/** Base (100%-attainment) rate a rep earns on a dollar of this category: target pay for the measure / quota. */
export function dealRate(rep: Rep, plan: Plan, cat: Category | ''): number {
  for (let j = 0; j < plan.measures.length && j < 2; j++) {
    const cats = SOURCE_CATS[plan.measures[j].source]
    if (cat && (cats[0] === cat || cats[1] === cat)) { const q = repQuota(rep, plan, j); return q > 0 ? (repTV(rep, plan) * plan.measures[j].weight) / q : 0 }
  }
  return 0
}

export function buildLedger(inp: Inputs): Line[] {
  const F = inp.setup.firstFY, t = inp.setup.payrollTaxPct
  const repById = new Map(inp.reps.map((r) => [r.id, r]))
  const lines: Line[] = []
  inp.deals.forEach((d, di) => {
    const close = idxOf(d.close, F)
    const hasSplit = !!d.splitRep && d.splitPct > 0
    const shares = [hasSplit ? 1 - d.splitPct : 1, hasSplit ? d.splitPct : 0]
    const T = years(d)
    const owner = repById.get(d.owner), split = hasSplit ? repById.get(d.splitRep) : undefined
    const mk = (slot: number, rep: Rep | undefined, cat: Category | '', idx: number, share: number, credit: number): Line => ({
      deal: d, dealIdx: di, slot, rep: rep?.id ?? '', cat, idx, share, credit: rep ? credit : 0, extras: 0, kicker: 0, spiff: 0, base: 0,
      hold: 0, releaseIdx: NEVER, failIdx: NEVER, forfeit: 0, clawback: 0, clawIdx: NEVER, capFamily: '', woIdx: NEVER, writeoff: 0, life: 0,
    })
    const ownerCat: Category = d.type
    // 0-1 owner and split partner
    ;[owner, split].forEach((rep, s) => {
      const plan = planOf(inp, rep)
      const L = mk(s, rep, ownerCat, close, shares[s], plan ? basisValue(d, plan.creditBasis) * shares[s] : 0)
      if (rep && plan && shares[s] > 0) {
        if (d.type !== 'Renewal') L.kicker = (plan.multiYearKicker * Math.max(0, T - 1) + (d.prepaid ? plan.prepayKicker : 0)) * d.acv * shares[s]
        for (const sp of inp.spiffs) {
          if (d.close >= sp.from && d.close <= sp.to && (sp.dealType === 'Any' || sp.dealType === d.type) && (sp.product === 'Any' || sp.product === d.product) && d.acv >= sp.minAcv && d.termMonths >= sp.minTermMonths)
            L.spiff += (sp.amount + sp.pctAcv * d.acv) * shares[s]
        }
        L.extras = L.kicker + L.spiff
        L.base = dealRate(rep, plan, ownerCat) * L.credit + L.extras
        // payout staging, clawbacks
        const win = plan.clawbackMonths
        // not paid yet and still inside the window at the as-of date: assume the invoice is collected next month
        const asOf = idxOf(inp.setup.asOf, F)
        const paid = d.paidDate ? idxOf(d.paidDate, F) : close + win > asOf ? Math.max(close, asOf) + 1 : NEVER
        const cancel = idxOf(d.cancelDate, F)
        const nonpay = paid === NEVER || paid >= close + win ? close + win : NEVER
        const cancelIn = cancel !== NEVER && cancel - close < win ? cancel : NEVER
        const fail = Math.min(nonpay, cancelIn)
        L.hold = (1 - plan.paidAtSigning) * L.base
        L.releaseIdx = paid !== NEVER && paid < fail ? paid : NEVER
        L.failIdx = fail
        if (fail !== NEVER) {
          const released = L.releaseIdx < fail
          L.forfeit = released ? 0 : L.hold
          const paidSoFar = plan.paidAtSigning * L.base + (released ? L.hold : 0)
          const factor = fail === cancelIn && plan.clawbackMethod === 'Prorated' ? 1 - (cancel - close) / win : 1
          L.clawback = paidSoFar * factor
          L.clawIdx = fail
        }
        // ASC 340-40 write-off when the contract ends early (cancelled or never paid)
        if (plan.capitalize) {
          const fam = d.type === 'Renewal' ? 'B' : 'A'
          const life = fam === 'A' ? inp.setup.amortMonths : inp.setup.renewalAmortMonths
          if (life > 12) {
            L.capFamily = fam; L.life = life
            const wo = Math.min(cancel, nonpay)
            if (wo !== NEVER) {
              const elapsed = wo - close + 1
              if (elapsed < life) { L.woIdx = wo; L.writeoff = L.base * (1 + t) * (life - elapsed) / life }
            }
          }
        }
      }
      lines.push(L)
    })
    // 2 SDR (new business they sourced)
    const sdr = repById.get(d.sdr), sdrPlan = planOf(inp, sdr)
    lines.push(mk(2, d.type === 'New' ? sdr : undefined, 'Sourced', close, 1, sdrPlan ? basisValue(d, sdrPlan.creditBasis) : 0))
    // 3-4 managers (team credit on new and expansion)
    ;[owner, split].forEach((rep, s) => {
      const mgr = rep && d.type !== 'Renewal' && shares[s] > 0 ? repById.get(rep.managerId) : undefined
      const mp = planOf(inp, mgr)
      lines.push(mk(3 + s, mgr, 'Team', close, shares[s], mp ? basisValue(d, mp.creditBasis) * shares[s] : 0))
    })
    // 5-10 ramp step-ups, credited at each anniversary (Year-1 ACV plans with step-up credit on)
    ;[owner, split].forEach((rep, s) => {
      const plan = planOf(inp, rep)
      for (let k = 1; k <= 3; k++) {
        const on = rep && plan && shares[s] > 0 && plan.creditBasis === 'Year-1 ACV' && plan.stepUpCredit && d.rampPct !== 0 && k < T
        const amt = on ? d.acv * (Math.pow(1 + d.rampPct, k) - Math.pow(1 + d.rampPct, k - 1)) * shares[s] : 0
        lines.push(mk(5 + s * 3 + (k - 1), on ? rep : undefined, ownerCat, close + 12 * k, shares[s], amt))
      }
    })
  })
  return lines
}

function sumAt(lines: Line[], rep: string, idxKey: 'idx' | 'releaseIdx' | 'failIdx' | 'clawIdx', valKey: keyof Line, m: number, slots?: number[]) {
  let s = 0
  for (const l of lines) if (l.rep === rep && l[idxKey] === m && (!slots || slots.includes(l.slot))) s += l[valKey] as number
  return s
}

export function runModel(inp: Inputs): Model {
  const N = N_MONTHS, F = inp.setup.firstFY, S = inp.setup
  const lines = buildLedger(inp)
  const reps: RepCalc[] = []
  for (const rep of inp.reps) {
    const plan = planOf(inp, rep)
    if (!plan) continue
    const tv = repTV(rep, plan)
    const [sy, sm] = ymOf(rep.start || `${F}-01-01`)
    const emp = z(), ramp = z(), factor = z(), kArr = z()
    for (let m = 0; m < N; m++) {
      const on = (!rep.start || rep.start <= monthEndIso(m, F)) && (!rep.end || rep.end >= monthStartIso(m, F))
      const k = (F + Math.floor(m / 12) - sy) * 12 + ((m % 12) + 1 - sm)
      kArr[m] = k
      emp[m] = on ? 1 : 0
      ramp[m] = rep.rampMonths > 0 && k < rep.rampMonths ? (k + 1) / (rep.rampMonths + 1) : 1
      factor[m] = emp[m] * ramp[m]
    }
    const fySum = (a: number[], m: number) => { const y0 = Math.floor(m / 12) * 12; let s = 0; for (let i = y0; i < y0 + 12 && i < N; i++) s += a[i]; return s }
    const measures: MeasureCalc[] = plan.measures.slice(0, 2).map((ms, j) => {
      const quota = repQuota(rep, plan, j)
      const cats = SOURCE_CATS[ms.source]
      const f1 = curve(1, plan.tiers, plan.cap)
      const mc: MeasureCalc = { source: ms.source, weight: ms.weight, quota, qFY: z(), tpFY: z(), credit: z(), cum: z(), att: z(), payF: z(), earnedCum: z(), earned: z(), f1, rate: 0 }
      for (let m = 0; m < N; m++) {
        mc.qFY[m] = quota * fySum(factor, m) / 12
        mc.tpFY[m] = tv * ms.weight * fySum(emp, m) / 12
        mc.credit[m] = ms.source === 'Meetings' ? (inp.meetings[rep.id]?.[m] ?? 0)
          : lines.reduce((s, l) => s + (l.rep === rep.id && l.idx === m && l.cat !== '' && (l.cat === cats[0] || l.cat === cats[1]) ? l.credit : 0), 0)
        mc.cum[m] = (m % 12 === 0 ? 0 : mc.cum[m - 1]) + mc.credit[m]
        mc.att[m] = mc.qFY[m] > 0 ? mc.cum[m] / mc.qFY[m] : 0
        mc.payF[m] = f1 > 0 ? curve(mc.att[m], plan.tiers, plan.cap) / f1 : 0
        mc.earnedCum[m] = mc.tpFY[m] * mc.payF[m]
        mc.earned[m] = mc.earnedCum[m] - (m % 12 === 0 ? 0 : mc.earnedCum[m - 1])
      }
      mc.rate = quota > 0 ? tv * ms.weight / quota / (f1 || 1) : 0
      return mc
    })
    const rc: RepCalc = {
      rep, plan, tv, ote: rep.ote ?? plan.ote, emp, ramp, factor, measures,
      extras: z(), disputes: z(), gross: z(), holds: z(), releases: z(), forfeits: z(), clawbacks: z(), eligible: z(), earnedNet: z(), flag: z(), acc: z(), payable: z(),
      active: z(), topUp: z(), capacity: z(), recCb: z(), cbBal: z(), recDraw: z(), dbBal: z(), statement: z(), cash: z(), capA: z(), capB: z(),
    }
    const per = plan.payFreq === 'Quarterly' ? 3 : 1
    const rec = rep.drawType === 'Recoverable'
    for (let m = 0; m < N; m++) {
      rc.extras[m] = sumAt(lines, rep.id, 'idx', 'extras', m, [0, 1])
      rc.disputes[m] = inp.disputes.reduce((s, d) => s + (d.repId === rep.id && d.status === 'Approved' && idxOf(d.resolved, F) === m ? d.amount : 0), 0)
      rc.gross[m] = measures.reduce((s, x) => s + x.earned[m], 0) + rc.extras[m] + rc.disputes[m]
      rc.holds[m] = sumAt(lines, rep.id, 'idx', 'hold', m, [0, 1])
      rc.releases[m] = sumAt(lines, rep.id, 'releaseIdx', 'hold', m, [0, 1])
      rc.forfeits[m] = sumAt(lines, rep.id, 'failIdx', 'forfeit', m, [0, 1])
      rc.clawbacks[m] = sumAt(lines, rep.id, 'clawIdx', 'clawback', m, [0, 1])
      rc.eligible[m] = rc.gross[m] - rc.holds[m] + rc.releases[m]
      rc.earnedNet[m] = rc.gross[m] - rc.forfeits[m]
      rc.flag[m] = per === 1 || m % 3 === 2 ? 1 : 0
      rc.acc[m] = (m === 0 || rc.flag[m - 1] ? 0 : rc.acc[m - 1]) + rc.eligible[m]
      rc.payable[m] = rc.flag[m] ? rc.acc[m] : 0
      rc.active[m] = rep.drawType !== 'None' && emp[m] && kArr[m] >= 0 && kArr[m] < rep.drawMonths ? 1 : 0
      rc.topUp[m] = rc.flag[m] && rc.active[m] ? Math.max(0, rep.drawMonthly * per - rc.payable[m]) : 0
      rc.capacity[m] = rc.flag[m] && !rc.active[m] ? S.recoveryCap * Math.max(0, rc.payable[m]) : 0
      const cbPrev = m ? rc.cbBal[m - 1] : 0, dbPrev = m ? rc.dbBal[m - 1] : 0
      rc.recCb[m] = Math.min(cbPrev + rc.clawbacks[m], rc.capacity[m])
      rc.cbBal[m] = cbPrev + rc.clawbacks[m] - rc.recCb[m]
      rc.recDraw[m] = Math.min(dbPrev, rc.capacity[m] - rc.recCb[m])
      rc.dbBal[m] = dbPrev + (rec ? rc.topUp[m] : 0) - rc.recDraw[m]
      rc.statement[m] = rc.flag[m] ? rc.payable[m] + rc.topUp[m] - rc.recCb[m] - rc.recDraw[m] : 0
      rc.cash[m] = m >= S.payLag ? rc.statement[m - S.payLag] : 0
      // ASC 340-40: which part of this month's earnings is a cost to obtain a contract
      if (plan.capitalize) {
        let a = 0, b = 0
        measures.forEach((x) => { if (x.source === 'Renewal ACV') b += x.earned[m]; else if (x.source !== 'Meetings') a += x.earned[m] })
        a += rc.extras[m]
        rc.capA[m] = S.amortMonths > 12 ? a * (1 + S.payrollTaxPct) : 0
        rc.capB[m] = S.renewalAmortMonths > 12 ? b * (1 + S.payrollTaxPct) : 0
      }
    }
    reps.push(rc)
  }

  // company roll-up and ASC 340-40
  const co = {
    gross: z(), capA: z(), capB: z(), expensed: z(), amort: z(), reduce: z(), writeoffs: z(), clawbacks: z(), forfeits: z(), topUpNR: z(), expense: z(), cash: z(),
    assetOpen: z(), assetClose: z(), accrued: z(), accruedCheck: z(), statement: z(), holdsOut: z(),
  }
  for (let m = 0; m < N; m++) {
    for (const r of reps) {
      co.gross[m] += r.gross[m]; co.capA[m] += r.capA[m]; co.capB[m] += r.capB[m]
      co.clawbacks[m] += r.clawbacks[m]; co.forfeits[m] += r.forfeits[m]; co.cash[m] += r.cash[m]; co.statement[m] += r.statement[m]
      if (r.rep.drawType === 'Non-recoverable') co.topUpNR[m] += r.topUp[m] * (1 + S.payrollTaxPct)
    }
    co.expensed[m] = co.gross[m] * (1 + S.payrollTaxPct) - co.capA[m] - co.capB[m]
    let am = 0
    for (let c = 0; c <= m; c++) {
      if (S.amortMonths > 12 && m - c < S.amortMonths) am += co.capA[c] / S.amortMonths
      if (S.renewalAmortMonths > 12 && m - c < S.renewalAmortMonths) am += co.capB[c] / S.renewalAmortMonths
    }
    for (const l of lines) {
      if (l.woIdx === m) co.writeoffs[m] += l.writeoff
      if (l.woIdx !== NEVER && m > l.woIdx && m <= l.idx + l.life - 1) co.reduce[m] += l.base * (1 + S.payrollTaxPct) / l.life
    }
    co.amort[m] = am - co.reduce[m]
    co.expense[m] = co.expensed[m] + co.amort[m] + co.writeoffs[m] + co.topUpNR[m] - co.clawbacks[m] - co.forfeits[m]
    co.assetOpen[m] = m ? co.assetClose[m - 1] : 0
    co.assetClose[m] = co.assetOpen[m] + co.capA[m] + co.capB[m] - co.amort[m] - co.writeoffs[m]
  }
  // accrued commissions (pre-tax) two ways: from costs and cash, and from holds + statements not yet paid
  let cumCost = 0, cumCash = 0, cumCR = 0, cumDR = 0, cumStmt = 0, cumHolds = 0
  for (let m = 0; m < N; m++) {
    let accOpen = 0
    for (const r of reps) {
      cumCost += r.earnedNet[m] - r.clawbacks[m] + (r.rep.drawType === 'Non-recoverable' ? r.topUp[m] : 0)
      cumCR += r.clawbacks[m] - r.recCb[m]
      cumDR += (r.rep.drawType === 'Recoverable' ? r.topUp[m] : 0) - r.recDraw[m]
      cumHolds += r.holds[m] - r.releases[m] - r.forfeits[m]
      accOpen += r.flag[m] ? 0 : r.acc[m]
    }
    cumCash += co.cash[m]; cumStmt += co.statement[m]
    co.holdsOut[m] = cumHolds
    co.accrued[m] = cumCost - cumCash + cumCR + cumDR
    co.accruedCheck[m] = cumHolds + accOpen + cumStmt - cumCash
  }

  const checks: Model['checks'] = []
  const maxDiff = Math.max(...co.accrued.map((v, m) => Math.abs(v - co.accruedCheck[m])))
  checks.push({ name: 'Accrued commissions tie out two ways', ok: maxDiff < 1, detail: `Largest difference ${maxDiff.toFixed(2)}` })
  checks.push({ name: 'Deferred commission asset never negative', ok: Math.min(...co.assetClose) > -1, detail: `Lowest balance ${Math.min(...co.assetClose).toFixed(0)}` })
  const badPlans = inp.plans.filter((p) => Math.abs(p.measures.reduce((s, x) => s + x.weight, 0) - 1) > 1e-6)
  checks.push({ name: 'Measure weights add to 100% in every plan', ok: badPlans.length === 0, detail: badPlans.map((p) => p.name).join(', ') || 'All plans' })
  const orphan = inp.deals.filter((d) => !inp.reps.some((r) => r.id === d.owner))
  checks.push({ name: 'Every deal has a rep on the roster', ok: orphan.length === 0, detail: orphan.map((d) => d.customer).join(', ') || 'All deals' })
  const badSplit = inp.deals.filter((d) => d.splitPct < 0 || d.splitPct > 1 || (d.splitPct > 0 && !d.splitRep))
  checks.push({ name: 'Splits are between 0% and 100% and name a partner', ok: badSplit.length === 0, detail: badSplit.map((d) => d.customer).join(', ') || 'All deals' })
  const noRep = reps.length !== inp.reps.length
  checks.push({ name: 'Every rep has a plan', ok: !noRep, detail: noRep ? 'A rep points to a missing plan' : 'All reps' })

  return { N, firstFY: F, lines, reps, byId: new Map(reps.map((r) => [r.rep.id, r])), co, checks }
}

// ---- reporting helpers ----
export const fySum = (a: number[], fy: number) => a.slice(fy * 12, fy * 12 + 12).reduce((s, v) => s + v, 0)
export const fyEnd = (a: number[], fy: number) => a[Math.min(a.length - 1, fy * 12 + 11)]

export interface RepKpi { r: RepCalc; credit: number; quota: number; att: number; target: number; earned: number; pctTarget: number; effRate: number; paid: number; clawbacks: number; base: number }
export function repKpis(m: Model, fy = 0): RepKpi[] {
  return m.reps.map((r) => {
    const m1 = r.measures[0]
    const credit = m1 ? fySum(m1.credit, fy) : 0, quota = m1 ? fyEnd(m1.qFY, fy) : 0
    const target = r.measures.reduce((s, x) => s + fyEnd(x.tpFY, fy), 0)
    const earned = fySum(r.gross, fy)
    const base = r.ote * (1 - r.plan.variablePct) * fySum(r.emp, fy) / 12
    return { r, credit, quota, att: quota ? credit / quota : 0, target, earned, pctTarget: target ? earned / target : 0, effRate: credit && m1?.source !== 'Meetings' ? earned / credit : 0, paid: fySum(r.cash, fy), clawbacks: fySum(r.clawbacks, fy), base }
  })
}
export function bookings(inp: Inputs, fy = 0, types: string[] = ['New', 'Expansion']) {
  return inp.deals.filter((d) => types.includes(d.type) && Math.floor(idxOf(d.close, inp.setup.firstFY) / 12) === fy && idxOf(d.close, inp.setup.firstFY) >= 0).reduce((s, d) => s + d.acv, 0)
}
export function companyKpis(inp: Inputs, m: Model, fy = 0) {
  const k = repKpis(m, fy)
  const newAcv = bookings(inp, fy)
  const salesRoles = ['AE', 'SDR', 'Manager']
  const salesComp = k.filter((x) => salesRoles.includes(x.r.plan.role)).reduce((s, x) => s + x.base + x.earned, 0)
  const variable = k.reduce((s, x) => s + x.earned, 0), target = k.reduce((s, x) => s + x.target, 0)
  const quotaReps = k.filter((x) => x.quota > 0 && x.r.plan.role !== 'Manager')
  const bands = [
    { label: 'Below 50%', n: quotaReps.filter((x) => x.att < 0.5).length },
    { label: '50% to 100%', n: quotaReps.filter((x) => x.att >= 0.5 && x.att < 1).length },
    { label: '100% to 150%', n: quotaReps.filter((x) => x.att >= 1 && x.att < 1.5).length },
    { label: '150% and above', n: quotaReps.filter((x) => x.att >= 1.5).length },
  ]
  const ae = k.filter((x) => x.r.plan.role === 'AE')
  const aeCredit = ae.reduce((s, x) => s + x.credit, 0), aeEarned = ae.reduce((s, x) => s + x.earned, 0)
  return {
    k, newAcv, renewals: bookings(inp, fy, ['Renewal']), variable, target, payoutPct: target ? variable / target : 0,
    costOfSales: newAcv ? salesComp / newAcv : 0, salesComp, aeEffRate: aeCredit ? aeEarned / aeCredit : 0,
    atQuota: quotaReps.length ? quotaReps.filter((x) => x.att >= 1).length / quotaReps.length : 0, quotaReps: quotaReps.length, bands,
    expense: fySum(m.co.expense, fy), cash: fySum(m.co.cash, fy), asset: fyEnd(m.co.assetClose, fy), clawbacks: fySum(m.co.clawbacks, fy) + fySum(m.co.forfeits, fy),
    quotaToOte: ae.length ? ae.reduce((s, x) => s + x.quota, 0) / ae.reduce((s, x) => s + x.r.ote * fySum(x.r.emp, fy) / 12, 0) : 0,
  }
}

/** Run plan-design scenarios on the same deals: each scenario replaces the AE plans' curve, cap and kickers. */
export function runScenarios(inp: Inputs) {
  const base = companyKpis(inp, runModel(inp))
  return [{ name: 'Current plan', k: base }, ...inp.scenarios.map((s) => {
    const alt = structuredClone(inp)
    alt.plans.forEach((p) => { if (p.role === 'AE') { p.tiers = structuredClone(s.tiers); p.cap = s.cap; p.multiYearKicker = s.multiYearKicker; p.prepayKicker = s.prepayKicker } })
    return { name: s.name, k: companyKpis(alt, runModel(alt)) }
  })]
}
