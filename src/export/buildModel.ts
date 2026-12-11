// Builds the live, formula-driven Excel model. Every payout is a formula back to the inputs (plans, roster, deals,
// SPIFFs, activity, disputes), so the workbook keeps working after download. Same logic as src/model/engine.ts;
// src/export/__tests__/reconcile.test.ts recalculates the file in LibreOffice and checks it against the web app.
import ExcelJS from 'exceljs'
import { excelSerial } from '../model/dates'
import { companyKpis, runScenarios, SLOT_NAMES, SLOTS, type Model } from '../model/engine'
import { CATEGORIES, CLAWBACK_METHODS, CREDIT_BASES, DEAL_TYPES, DISPUTE_STATUS, DRAW_TYPES, MAX_TIERS, PAY_FREQS, PRODUCTS, REGIONS, ROLES, SOURCES, SOURCE_CATS, type Inputs } from '../model/types'
import { addKey, Book, F, L, MCOL, NAVY, GREY, R_PER, Sheet, shadeActuals, applyStyle, type Val } from './xl'

const d = (iso: string) => (iso ? excelSerial(iso.slice(0, 10)) : null)
const yn = (b: boolean) => (b ? 'Yes' : 'No')
const list = (vals: readonly string[]) => ({ type: 'list' as const, allowBlank: true, formulae: [`"${vals.join(',')}"`] })
const SPARE_PLANS = 2, SPARE_REPS = 4, SPARE_DEALS = 15, SPARE_SPIFFS = 6, SPARE_DISPUTES = 10

export async function buildWorkbook(inp: Inputs, model: Model): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook()
  wb.creator = 'Sales Commission Calculator'
  wb.calcProperties = { fullCalcOnLoad: true }
  const N = model.N
  const b = new Book(wb, N, inp.setup.company)
  const ML = L(MCOL), MZ = L(MCOL + N - 1)
  const NAV = 'FF0B2545', OUT = 'FFA8854A', INP = 'FF1F4E79', CALC = 'FF94A3B8'
  const defs: [string, string, string, boolean, string][] = [
    ['Cover', 'Sales Commission Calculator', 'Contents and conventions', false, NAV],
    ['Setup', 'Setup', 'Timing, payroll, accounting and recovery settings', false, INP],
    ['Plans', 'Compensation Plans', 'OTE, pay mix, measures, payout curve, kickers and governance by plan', false, INP],
    ['Roster', 'Sales Roster', 'Reps, plans, managers, ramp, quota overrides and draws', false, INP],
    ['Deals', 'Deals', 'Closed-won bookings: customer, owner, split, SDR, ACV, term, ramp, payment and cancellation', false, INP],
    ['SPIFFs', 'SPIFFs', 'Short-term bonuses by date window, deal type, product, size and term', false, INP],
    ['Activity', 'SDR Activity', 'Qualified meetings by month (SDR plans)', true, INP],
    ['Disputes', 'Dispute Log', 'Statement disputes: reason, amount, status and resolution', false, INP],
    ['Ledger', 'Credit Ledger', 'Every deal split into credit lines: owner, split, SDR, managers, ramp step-ups', false, CALC],
    ['Calc', 'Commission Calculation', 'By rep and month: credit, attainment, payout curve, holds, clawbacks, draws, payouts', true, CALC],
    ['Statements', 'Rep Statements', `Fiscal ${inp.setup.firstFY}: plan, attainment and every credited deal by rep`, false, OUT],
    ['Summary', 'Summary & KPIs', `Fiscal ${inp.setup.firstFY}: attainment, payout, cost of sales and distribution`, false, OUT],
    ['ASC 340-40', 'Commission Expense & ASC 340-40', 'Capitalized commissions, amortization, write-offs, expense vs cash, accruals', true, OUT],
    ['Scenarios', 'Plan Design Scenarios', 'Alternative AE payout curves on the same deals (values from the web app)', false, OUT],
    ['Checks', 'Model Checks', 'Integrity checks', false, CALC],
  ]
  for (const [n, t, s, m, tab] of defs) b.add(n, t, s, m, tab)
  const S = (n: string) => b.sheets.get(n)!

  // ---------------- Setup ----------------
  const st = S('Setup')
  st.ws.getColumn(3).width = 16; st.ws.getColumn(4).width = 70
  addKey(st)
  st.section('Model settings', 4)
  const setupRow = (label: string, name: string, v: Val, fmt: keyof typeof F | undefined, note: string, input = true, dv?: ReturnType<typeof list>) => {
    const r = st.row(label, { attrs: [v, note], attrFmt: [fmt ?? null, null], attrStyle: [input ? 'input' : 'calc', 'muted'] })
    b.name(name, st.abs('C', r))
    if (dv) st.ws.getCell(r, 3).dataValidation = dv
    return r
  }
  setupRow('Company', 'Company', inp.setup.company, undefined, 'Shown on every tab')
  setupRow('First fiscal year', 'FirstFY', inp.setup.firstFY, 'idx', 'Fiscal year = calendar year. The model runs 24 months from January of this year.')
  setupRow('Model start', 'ModelStart', { f: 'DATE(FirstFY,1,1)' }, 'dateLong', 'First month of the timeline', false)
  setupRow('As-of date', 'AsOf', d(inp.setup.asOf), 'dateLong', 'Months up to this date are actuals; unpaid invoices still inside their window are assumed collected next month')
  setupRow('As-of month index', 'AsOfIdx', { f: '(YEAR(AsOf)-FirstFY)*12+MONTH(AsOf)-1' }, 'idx', 'Month number of the as-of date (0 = first month)', false)
  setupRow('Payout lag (months)', 'PayLag', inp.setup.payLag, 'int', 'Months between the statement and payroll')
  setupRow('Employer payroll tax on commissions', 'Tax', inp.setup.payrollTaxPct, 'pct', 'Added to commission cost and capitalized with it')
  setupRow('Amortization, new and expansion (months)', 'AmortA', inp.setup.amortMonths, 'int', 'ASC 340-40 period: initial term, or expected customer life when renewal commissions are not commensurate')
  setupRow('Amortization, renewals (months)', 'AmortB', inp.setup.renewalAmortMonths, 'int', '12 or less = practical expedient: expensed as incurred')
  setupRow('Recovery cap (share of a statement)', 'RecCap', inp.setup.recoveryCap, 'pct', 'Most a statement can be reduced to recover clawbacks and recoverable draws')
  setupRow('Dispute window (days)', 'DisputeDays', inp.setup.disputeDays, 'int', 'Days after a statement within which a rep can raise a dispute')
  st.section('Measure sources and the credit categories they count', 4)
  st.heads(['Category 1', 'Category 2'], 3, 'Source')
  const src0 = st.r
  for (const s of SOURCES) st.row(s, { attrs: [SOURCE_CATS[s][0] || null, SOURCE_CATS[s][1] || null] })
  b.name('SrcTbl', `${st.ref}!$B$${src0}:$D$${st.r - 1}`)
  st.note('Ledger categories: New and Expansion (owner and split), Renewal (CSM owner), Sourced (SDR on new logos), Team (manager of the owner and split partner).')

  // ---------------- Plans ----------------
  const pl = S('Plans')
  addKey(pl)
  const P = inp.plans.length + SPARE_PLANS, PC = (i: number) => L(3 + i), PZ = PC(P - 1)
  for (let i = 0; i < P; i++) pl.ws.getColumn(3 + i).width = 15
  pl.r = 6
  pl.heads(Array.from({ length: P }, (_, i) => inp.plans[i]?.name ?? 'Spare'), 3, 'Plan')
  const plRow: Record<string, number> = {}
  const pRow = (key: string, label: string, get: (i: number) => Val, fmt?: keyof typeof F, input = true, dv?: ReturnType<typeof list>, indent = 1) => {
    const r = pl.row(label, { indent })
    for (let i = 0; i < P; i++) {
      const v = i < inp.plans.length ? get(i) : null
      const c = pl.set(r, 3 + i, v, fmt, input ? 'input' : 'calc')
      if (input && dv) c.dataValidation = dv
    }
    if (!input) for (let i = inp.plans.length; i < P; i++) pl.set(r, 3 + i, get(i), fmt, 'calc')
    plRow[key] = r
    b.name(`PL_${key}`, `${pl.ref}!$C$${r}:$${PZ}$${r}`)
    return r
  }
  const pp = (i: number) => inp.plans[i]
  pl.section('Plan', 2 + P)
  pRow('ID', 'Plan ID', (i) => pp(i).id)
  pRow('Name', 'Name', (i) => pp(i).name)
  pRow('Role', 'Role', (i) => pp(i).role, undefined, true, list(ROLES))
  pl.section('Pay', 2 + P)
  pRow('OTE', 'On-target earnings (OTE)', (i) => pp(i).ote, 'num')
  pRow('Var', 'Variable share of OTE', (i) => pp(i).variablePct, 'pct')
  pRow('TV', 'Target variable pay', (i) => ({ f: `${PC(i)}${plRow.OTE}*${PC(i)}${plRow.Var}` }), 'num', false)
  pl.section('Measures (weights add to 100%)', 2 + P)
  for (const j of [1, 2]) {
    pRow(`M${j}Src`, `Measure ${j}: paid on`, (i) => pp(i).measures[j - 1]?.source ?? null, undefined, true, list(SOURCES))
    pRow(`M${j}W`, `Measure ${j}: weight`, (i) => pp(i).measures[j - 1]?.weight ?? null, 'pct')
    pRow(`M${j}Q`, `Measure ${j}: default annual quota`, (i) => pp(i).measures[j - 1]?.quota ?? null, 'num')
  }
  pl.section('Payout curve: marginal tiers (attainment from, rate multiplier)', 2 + P)
  for (let t = 1; t <= MAX_TIERS; t++) {
    pRow(`T${t}From`, `Tier ${t}: from attainment`, (i) => pp(i).tiers[t - 1]?.from ?? null, 'pct')
    pRow(`T${t}Mult`, `Tier ${t}: rate multiplier`, (i) => pp(i).tiers[t - 1]?.mult ?? null, 'mult')
  }
  pRow('Cap', 'Attainment cap (blank = uncapped)', (i) => pp(i).cap, 'pct')
  pl.section('Crediting and timing', 2 + P)
  pRow('Freq', 'Pay frequency', (i) => pp(i).payFreq, undefined, true, list(PAY_FREQS))
  pRow('Basis', 'Credit basis', (i) => pp(i).creditBasis, undefined, true, list(CREDIT_BASES))
  pRow('Step', 'Credit ramp step-ups at anniversary', (i) => yn(pp(i).stepUpCredit), undefined, true, list(['Yes', 'No']))
  pRow('MYK', 'Multi-year kicker (% of ACV per extra year)', (i) => pp(i).multiYearKicker, 'pct')
  pRow('PPK', 'Prepay kicker (% of ACV)', (i) => pp(i).prepayKicker, 'pct')
  pl.section('Governance and accounting', 2 + P)
  pRow('ClawM', 'Clawback window (months)', (i) => pp(i).clawbackMonths, 'int')
  pRow('ClawMeth', 'Clawback method', (i) => pp(i).clawbackMethod, undefined, true, list(CLAWBACK_METHODS))
  pRow('PaS', 'Paid at signing (rest when invoice is paid)', (i) => pp(i).paidAtSigning, 'pct')
  pRow('Cap340', 'Capitalize under ASC 340-40', (i) => yn(pp(i).capitalize), undefined, true, list(['Yes', 'No']))
  pl.section('Payout curve helpers', 2 + P)
  for (let t = 1; t <= MAX_TIERS; t++) {
    pRow(`Lo${t}`, `Tier ${t} lower bound`, (i) => ({ f: `IF(${PC(i)}${plRow[`T${t}From`]}="",99,${PC(i)}${plRow[`T${t}From`]})` }), 'pct', false)
    pRow(`Hi${t}`, `Tier ${t} upper bound`, (i) => (t < MAX_TIERS ? { f: `IF(${PC(i)}${plRow[`T${t + 1}From`]}="",99,${PC(i)}${plRow[`T${t + 1}From`]})` } : 99), 'pct', false)
    pRow(`R${t}`, `Tier ${t} multiplier`, (i) => ({ f: `N(${PC(i)}${plRow[`T${t}Mult`]})` }), 'mult', false)
  }
  pRow('CapEff', 'Cap used (99 = uncapped)', (i) => ({ f: `IF(N(${PC(i)}${plRow.Cap})>0,${PC(i)}${plRow.Cap},99)` }), 'pct', false)
  const curveF = (a: string, c: string) => Array.from({ length: MAX_TIERS }, (_, k) => `${c}${plRow[`R${k + 1}`]}*MAX(0,MIN(MIN(${a},${c}${plRow.CapEff}),${c}${plRow[`Hi${k + 1}`]})-${c}${plRow[`Lo${k + 1}`]})`).join('+')
  pRow('F1', 'Curve value at 100% (normaliser)', (i) => ({ f: curveF('1', PC(i)) }), 'num2', false)
  pRow('Rate', 'Base commission rate, measure 1 (at default quota)', (i) => ({ f: `IF(AND(N(${PC(i)}${plRow.M1Q})>0,${PC(i)}${plRow.F1}>0),${PC(i)}${plRow.TV}*${PC(i)}${plRow.M1W}/${PC(i)}${plRow.M1Q}/${PC(i)}${plRow.F1},0)` }), 'pct', false)
  pl.section('Payout as % of target variable at each attainment level', 2 + P)
  for (const a of [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3]) {
    const r = pl.row(`At ${Math.round(a * 100)}% attainment`, { indent: 1 })
    for (let i = 0; i < P; i++) pl.set(r, 3 + i, { f: `IF(${PC(i)}${plRow.F1}>0,(${curveF(String(a), PC(i))})/${PC(i)}${plRow.F1},0)` }, 'pct', a === 1 ? 'sub' : 'calc')
  }
  pl.note('Tiers are marginal: each band\'s multiplier applies only to attainment inside that band. The curve is scaled so 100% attainment pays 100% of target.')
  pl.ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 6, showGridLines: false }]

  // ---------------- Roster ----------------
  const ro = S('Roster')
  addKey(ro)
  const rosterIn = ['Rep ID', 'Name', 'Plan ID', 'Manager ID', 'Region', 'Start', 'End', 'Ramp months', 'Quota 1 override', 'Quota 2 override', 'OTE override', 'Draw type', 'Draw per month', 'Draw months']
  const rosterCalc = ['Plan col', 'OTE', 'Variable %', 'Target variable', 'M1 source', 'M1 weight', 'Quota 1', 'M2 source', 'M2 weight', 'Quota 2', 'M1 cat 1', 'M1 cat 2', 'M2 cat 1', 'M2 cat 2', 'Rate M1', 'Rate M2', 'Credit basis', 'Pay freq', 'Capitalize', 'Clawback months', 'Clawback method', 'Paid at signing', 'Step-up credit', 'Multi-year kicker', 'Prepay kicker', 'Manager name']
  ro.r = 6
  ro.heads([...rosterIn, ...rosterCalc])
  ;[10, 16, 9, 11, 15, 11, 11, 9, 12, 12, 12, 15, 11, 9].forEach((w, i) => (ro.ws.getColumn(3 + i).width = w))
  for (let i = 0; i < rosterCalc.length; i++) ro.ws.getColumn(17 + i).width = 12
  const R0 = ro.r, RN = inp.reps.length + SPARE_REPS, RZ = R0 + RN - 1
  const roCol: Record<string, string> = {}
  const roName = (key: string, col: number) => { roCol[key] = L(col); b.name(`RO_${key}`, `${ro.ref}!$${L(col)}$${R0}:$${L(col)}$${RZ}`) }
  ;['ID', 'Name', 'PlanID', 'Mgr', 'Region', 'Start', 'End', 'Ramp', 'Q1o', 'Q2o', 'OTEo', 'DrawType', 'DrawAmt', 'DrawM'].forEach((k, i) => roName(k, 3 + i))
  ;['PlanCol', 'OTE', 'Var', 'TV', 'M1Src', 'M1W', 'Q1', 'M2Src', 'M2W', 'Q2', 'M1C1', 'M1C2', 'M2C1', 'M2C2', 'Rate1', 'Rate2', 'Basis', 'Freq', 'Cap', 'ClawM', 'ClawMeth', 'PaS', 'Step', 'MYK', 'PPK', 'MgrName'].forEach((k, i) => roName(k, 17 + i))
  for (let i = 0; i < RN; i++) {
    const r = R0 + i, x = inp.reps[i]
    const vals: Val[] = x ? [x.id, x.name, x.planId, x.managerId || null, x.region, d(x.start), d(x.end), x.rampMonths, x.quota1, x.quota2, x.ote, x.drawType, x.drawMonthly, x.drawMonths] : Array(14).fill(null)
    const fm: (keyof typeof F | undefined)[] = [, , , , , 'dateLong', 'dateLong', 'int', 'num', 'num', 'num', , 'num', 'int']
    vals.forEach((v, k) => { const c = ro.set(r, 3 + k, v, fm[k], 'input'); if (k === 11) c.dataValidation = list(DRAW_TYPES); if (k === 4) c.dataValidation = list(REGIONS) })
    const c = (k: string) => `${roCol[k]}${r}`
    const pc = c('PlanCol'), ok = `${pc}=0`
    const idx = (n: string, text = false) => ({ f: `IF(${ok},${text ? '""' : 0},${text ? `INDEX(PL_${n},${pc})&""` : `N(INDEX(PL_${n},${pc}))`})` })
    const calc: Val[] = [
      { f: `IF(${c('PlanID')}="",0,IFERROR(MATCH(${c('PlanID')},PL_ID,0),0))` },
      { f: `IF(${ok},0,IF(${c('OTEo')}="",N(INDEX(PL_OTE,${pc})),${c('OTEo')}))` },
      idx('Var'),
      { f: `${c('OTE')}*${c('Var')}` },
      idx('M1Src', true), idx('M1W'),
      { f: `IF(${ok},0,IF(${c('Q1o')}="",N(INDEX(PL_M1Q,${pc})),${c('Q1o')}))` },
      idx('M2Src', true), idx('M2W'),
      { f: `IF(${ok},0,IF(${c('Q2o')}="",N(INDEX(PL_M2Q,${pc})),${c('Q2o')}))` },
      { f: `IFERROR(VLOOKUP(${c('M1Src')},SrcTbl,2,0)&"","")` }, { f: `IFERROR(VLOOKUP(${c('M1Src')},SrcTbl,3,0)&"","")` },
      { f: `IFERROR(VLOOKUP(${c('M2Src')},SrcTbl,2,0)&"","")` }, { f: `IFERROR(VLOOKUP(${c('M2Src')},SrcTbl,3,0)&"","")` },
      { f: `IF(${c('Q1')}>0,${c('TV')}*${c('M1W')}/${c('Q1')},0)` }, { f: `IF(${c('Q2')}>0,${c('TV')}*${c('M2W')}/${c('Q2')},0)` },
      idx('Basis', true), idx('Freq', true), idx('Cap340', true), idx('ClawM'), idx('ClawMeth', true), idx('PaS'), idx('Step', true), idx('MYK'), idx('PPK'),
      { f: `IF(${c('Mgr')}="","",IFERROR(INDEX(RO_Name,MATCH(${c('Mgr')},RO_ID,0)),"Not on roster"))` },
    ]
    const cf: (keyof typeof F | undefined)[] = ['idx', 'num', 'pct', 'num', , 'pct', 'num', , 'pct', 'num', , , , , 'pct', 'pct', , , , 'int', , 'pct', , 'pct', 'pct']
    calc.forEach((v, k) => ro.set(r, 17 + k, v, cf[k], 'calc'))
  }
  ro.r = RZ + 1
  ro.note('Blank overrides use the plan default. Ramp: quota in month k of tenure is (k+1)/(ramp months+1) of full quota until ramped. Columns from Plan col onward are formulas.')
  ro.ws.views = [{ state: 'frozen', xSplit: 4, ySplit: 6, showGridLines: false }]

  // ---------------- SPIFFs ----------------
  const sp = S('SPIFFs')
  addKey(sp)
  sp.r = 6
  sp.heads(['ID', 'Name', 'From', 'To', 'Deal type', 'Product', 'Min ACV', 'Min term (months)', 'Fixed amount', '% of ACV'])
  ;[8, 40, 11, 11, 11, 20, 11, 11, 12, 10].forEach((w, i) => (sp.ws.getColumn(3 + i).width = w))
  const SP0 = sp.r, SPZ = SP0 + inp.spiffs.length + SPARE_SPIFFS - 1
  for (let i = SP0; i <= SPZ; i++) {
    const x = inp.spiffs[i - SP0]
    const vals: Val[] = x ? [x.id, x.name, d(x.from), d(x.to), x.dealType, x.product, x.minAcv, x.minTermMonths, x.amount, x.pctAcv] : Array(10).fill(null)
    const fm: (keyof typeof F | undefined)[] = [, , 'dateLong', 'dateLong', , , 'num', 'int', 'num', 'pct']
    vals.forEach((v, k) => { const c = sp.set(i, 3 + k, v, fm[k], 'input'); if (k === 4) c.dataValidation = list(['Any', ...DEAL_TYPES]); if (k === 5) c.dataValidation = list(['Any', ...PRODUCTS]) })
  }
  ;[['From', 'E'], ['To', 'F'], ['Type', 'G'], ['Prod', 'H'], ['Min', 'I'], ['Term', 'J'], ['Amt', 'K'], ['Pct', 'L']].forEach(([k, c]) => b.name(`SP_${k}`, `${sp.ref}!$${c}$${SP0}:$${c}$${SPZ}`))
  sp.r = SPZ + 1
  sp.note('A deal qualifies when it closes inside the window and meets every filter. Paid to the owner and split partner by their share, in the close month, outside quota.')

  // ---------------- Deals ----------------
  const dl = S('Deals')
  addKey(dl)
  dl.r = 6
  dl.heads(['Deal ID', 'Customer', 'Type', 'Product', 'Close date', 'Owner', 'Split rep', 'Split %', 'SDR', 'ACV (year 1)', 'Term (months)', 'Ramp % / year', 'Prepaid', 'First invoice paid', 'Cancelled', 'Close month #', 'Years', 'TCV', 'Average ACV', 'Has split', 'Cancel month #'])
  ;[9, 26, 11, 19, 11, 8, 9, 8, 8, 12, 9, 9, 8, 11, 11, 9, 8, 12, 12, 8, 9].forEach((w, i) => (dl.ws.getColumn(3 + i).width = w))
  const D0 = dl.r, DN = inp.deals.length + SPARE_DEALS, DZ = D0 + DN - 1
  for (let i = 0; i < DN; i++) {
    const r = D0 + i, x = inp.deals[i]
    const vals: Val[] = x ? [x.id, x.customer, x.type, x.product, d(x.close), x.owner, x.splitRep || null, x.splitPct || null, x.sdr || null, x.acv, x.termMonths, x.rampPct || null, yn(x.prepaid), d(x.paidDate), d(x.cancelDate)] : Array(15).fill(null)
    const fm: (keyof typeof F | undefined)[] = [, , , , 'dateLong', , , 'pct', , 'num', 'int', 'pct', , 'dateLong', 'dateLong']
    vals.forEach((v, k) => { const c = dl.set(r, 3 + k, v, fm[k], 'input'); if (k === 2) c.dataValidation = list(DEAL_TYPES); if (k === 3) c.dataValidation = list(PRODUCTS); if (k === 12) c.dataValidation = list(['Yes', 'No']) })
    const tcv = Array.from({ length: 5 }, (_, k) => `(1+N(N${r}))^${k}*MIN(1,MAX(0,S${r}-${k}))`).join('+')
    const calc: Val[] = [
      { f: `IF(G${r}="",999,(YEAR(G${r})-FirstFY)*12+MONTH(G${r})-1)` },
      { f: `MAX(1,N(M${r}))/12` },
      { f: `N(L${r})*(${tcv})` },
      { f: `T${r}/S${r}` },
      { f: `IF(AND(I${r}<>"",N(J${r})>0),1,0)` },
      { f: `IF(Q${r}="",999,(YEAR(Q${r})-FirstFY)*12+MONTH(Q${r})-1)` },
    ]
    const cf: (keyof typeof F)[] = ['idx', 'num2', 'num', 'num', 'int', 'idx']
    calc.forEach((v, k) => dl.set(r, 18 + k, v, cf[k], 'calc'))
  }
  dl.r = DZ + 1
  dl.note('Add deals in the blank rows (each has its credit lines ready on the Ledger tab). Blank "first invoice paid" inside the clawback window = assumed collected the month after the as-of date.')
  dl.ws.views = [{ state: 'frozen', xSplit: 4, ySplit: 6, showGridLines: false }]
  dl.ws.autoFilter = { from: { row: 6, column: 3 }, to: { row: DZ, column: 23 } }

  // ---------------- Activity ----------------
  const ac = S('Activity')
  addKey(ac, ['actual'])
  ac.ws.getColumn(3).width = 9
  ac.section('Qualified meetings by rep')
  ac.heads(['Rep ID'], 3)
  const AC0 = ac.r
  for (const rp of inp.reps) {
    const isSdr = inp.plans.find((p) => p.id === rp.planId)?.measures.some((m) => m.source === 'Meetings')
    ac.row(rp.name, { attrs: [rp.id], month: (_X, m) => (isSdr ? inp.meetings[rp.id]?.[m] ?? 0 : null), fmt: 'int', monthStyle: isSdr ? 'input' : 'calc' })
  }
  const ACZ = ac.r - 1
  shadeActuals(ac, AC0, ACZ)
  ac.ws.views = [{ state: 'frozen', xSplit: 7, ySplit: 7, showGridLines: false }]

  // ---------------- Disputes ----------------
  const ds = S('Disputes')
  addKey(ds)
  ds.r = 6
  ds.heads(['ID', 'Rep ID', 'Deal ID', 'Raised', 'Reason', 'Amount', 'Status', 'Resolved', 'Resolution', 'Paid in month #', 'Days to resolve', 'Inside window'])
  ;[7, 8, 9, 11, 38, 11, 10, 11, 52, 10, 10, 10].forEach((w, i) => (ds.ws.getColumn(3 + i).width = w))
  const DS0 = ds.r, DSZ = DS0 + inp.disputes.length + SPARE_DISPUTES - 1
  for (let r = DS0; r <= DSZ; r++) {
    const x = inp.disputes[r - DS0]
    const vals: Val[] = x ? [x.id, x.repId, x.dealId || null, d(x.raised), x.reason, x.amount, x.status, d(x.resolved), x.resolution || null] : Array(9).fill(null)
    const fm: (keyof typeof F | undefined)[] = [, , , 'dateLong', , 'num', , 'dateLong']
    vals.forEach((v, k) => { const c = ds.set(r, 3 + k, v, fm[k], 'input'); if (k === 6) c.dataValidation = list(DISPUTE_STATUS) })
    ds.set(r, 12, { f: `IF(J${r}="",999,(YEAR(J${r})-FirstFY)*12+MONTH(J${r})-1)` }, 'idx', 'calc')
    ds.set(r, 13, { f: `IF(OR(F${r}="",J${r}=""),"",J${r}-F${r})` }, 'int', 'calc')
    ds.set(r, 14, { f: `IF(F${r}="","",IF(F${r}<=AsOf,IF(OR(I${r}<>"Open",AsOf-F${r}<=DisputeDays),"Yes","Overdue"),"Yes"))` }, undefined, 'calc')
  }
  ;[['Rep', 'D'], ['Amt', 'H'], ['Status', 'I'], ['Idx', 'L']].forEach(([k, c]) => b.name(`DS_${k}`, `${ds.ref}!$${c}$${DS0}:$${c}$${DSZ}`))
  ds.r = DSZ + 1
  ds.note('Approved disputes are paid as an adjustment in the month they are resolved. Rejected and open disputes stay on the log as the audit trail.')

  // ---------------- Ledger ----------------
  const lg = S('Ledger')
  addKey(lg, ['link'])
  lg.r = 6
  lg.ws.getColumn(2).width = 24
  const lgHeads = ['Deal row', 'Line', 'Rep', 'Category', 'Month #', 'Share', 'Credit', 'Kicker', 'SPIFF', 'Kicker + SPIFF', 'Base commission', 'Held until paid', 'Paid month #', 'Fail month #', 'Released month #', 'Forfeited hold', 'Clawback', 'ASC life (months)', 'Write-off month #', 'Write-off', 'Amortization stopped / month', 'Roster row', 'Clawback window', 'Cancel in window #', 'Non-payment #']
  lg.heads(lgHeads, 3, 'Deal · line')
  lgHeads.forEach((_, i) => (lg.ws.getColumn(3 + i).width = i === 1 ? 16 : 11))
  const LG0 = lg.r
  const DLc = (c: string, r: number) => `Deals!$${c}$${r}`
  for (let i = 0; i < DN; i++) {
    const dr = D0 + i, x = inp.deals[i]
    const base = lg.r
    const rowOf = (slot: number) => base + slot
    for (let s = 0; s < SLOTS; s++) {
      const r = lg.r++
      const D = (c: string) => DLc(c, dr)
      const lbl = { f: `IF(${D('C')}="","(blank deal row)",${D('C')}&" · ${SLOT_NAMES[s]}")` }
      lg.set(r, 2, lbl, undefined, 'link')
      lg.set(r, 3, dr, 'idx', 'calc'); lg.set(r, 4, SLOT_NAMES[s], undefined, 'calc')
      const X = `X${r}`, rr = (k: string) => `INDEX(RO_${k},${X})`
      const basisVal = `IF(${rr('Basis')}="TCV",${D('T')},IF(${rr('Basis')}="Average ACV",${D('U')},N(${D('L')})))`
      const f: Record<string, Val> = {}
      if (s <= 1) {
        f.E = s === 0 ? { f: `IF(${D('C')}="","",${D('H')}&"")` } : { f: `IF(AND(${D('V')}=1,${D('C')}<>""),${D('I')}&"","")` }
        f.F = { f: `${D('E')}&""` }
        f.H = s === 0 ? { f: `1-${D('V')}*N(${D('J')})` } : { f: `${D('V')}*N(${D('J')})` }
        f.I = { f: `IF(${X}=0,0,${basisVal}*H${r})` }
        f.J = { f: `IF(OR(${X}=0,${D('E')}="Renewal"),0,(${rr('MYK')}*MAX(0,${D('S')}-1)+IF(${D('O')}="Yes",${rr('PPK')},0))*N(${D('L')})*H${r})` }
        f.K = { f: `IF(${X}=0,0,SUMPRODUCT((SP_From<=${D('G')})*(SP_To>=${D('G')})*(((SP_Type="Any")+(SP_Type=${D('E')}))>0)*(((SP_Prod="Any")+(SP_Prod=${D('F')}))>0)*(SP_Min<=N(${D('L')}))*(SP_Term<=N(${D('M')}))*(SP_Amt+SP_Pct*N(${D('L')})))*H${r})` }
        f.L = { f: `J${r}+K${r}` }
        f.M = { f: `IF(${X}=0,0,IF(OR(F${r}=${rr('M1C1')},F${r}=${rr('M1C2')}),${rr('Rate1')},IF(OR(F${r}=${rr('M2C1')},F${r}=${rr('M2C2')}),${rr('Rate2')},0))*I${r}+L${r})` }
        f.N = { f: `IF(${X}=0,0,(1-${rr('PaS')})*M${r})` }
        f.O = { f: `IF(${D('P')}<>"",(YEAR(${D('P')})-FirstFY)*12+MONTH(${D('P')})-1,IF(G${r}+Y${r}>AsOfIdx,MAX(G${r},AsOfIdx)+1,999))` }
        f.P = { f: `IF(${X}=0,999,MIN(AB${r},AA${r}))` }
        f.Q = { f: `IF(O${r}<P${r},O${r},999)` }
        f.R = { f: `IF(P${r}=999,0,IF(Q${r}<P${r},0,N${r}))` }
        f.S = { f: `IF(P${r}=999,0,(${rr('PaS')}*M${r}+IF(Q${r}<P${r},N${r},0))*IF(AND(P${r}=AA${r},${rr('ClawMeth')}="Prorated"),1-(${D('W')}-G${r})/Y${r},1))` }
        const life = `IF(${D('E')}="Renewal",AmortB,AmortA)`
        f.T = { f: `IF(${X}=0,0,IF(AND(${rr('Cap')}="Yes",${life}>12),${life},0))` }
        const wo = `MIN(${D('W')},AB${r})`
        f.U = { f: `IF(AND(T${r}>0,${wo}<>999),IF(${wo}-G${r}+1<T${r},${wo},999),999)` }
        f.V = { f: `IF(U${r}=999,0,M${r}*(1+Tax)*(T${r}-(U${r}-G${r}+1))/T${r})` }
        f.W = { f: `IF(U${r}=999,0,M${r}*(1+Tax)/T${r})` }
        f.Y = { f: `IF(${X}=0,0,${rr('ClawM')})` }
        f.AA = { f: `IF(AND(${D('W')}<>999,${D('W')}-G${r}<Y${r}),${D('W')},999)` }
        f.AB = { f: `IF(OR(O${r}=999,O${r}>=G${r}+Y${r}),G${r}+Y${r},999)` }
      } else {
        if (s === 2) {
          f.E = { f: `IF(AND(${D('C')}<>"",${D('E')}="New"),${D('K')}&"","")` }
          f.F = 'Sourced'; f.H = 1
        } else if (s <= 4) {
          const o = rowOf(s - 3)
          f.E = { f: `IF(AND(E${o}<>"",${D('E')}<>"Renewal",H${o}>0,X${o}>0),IFERROR(INDEX(RO_Mgr,X${o})&"",""),"")` }
          f.F = 'Team'; f.H = { f: `H${o}` }
        } else {
          const o = rowOf(s <= 7 ? 0 : 1), k = s <= 7 ? s - 4 : s - 7
          f.E = { f: `IF(X${o}=0,"",IF(AND(H${o}>0,INDEX(RO_Basis,X${o})="Year-1 ACV",INDEX(RO_Step,X${o})="Yes",N(${D('N')})<>0,${k}<${D('S')}),E${o},""))` }
          f.F = { f: `${D('E')}&""` }; f.H = { f: `H${o}` }
        }
        if (s <= 4) f.I = { f: `IF(${X}=0,0,${basisVal}*H${r})` }
        else { const k = s <= 7 ? s - 4 : s - 7; f.I = { f: `IF(E${r}="",0,N(${D('L')})*((1+N(${D('N')}))^${k}-(1+N(${D('N')}))^${k - 1})*H${r})` } }
        for (const c of ['J', 'K', 'L', 'M', 'N', 'R', 'S', 'T', 'V', 'W', 'Y']) f[c] = 0
        for (const c of ['O', 'P', 'Q', 'U', 'AA', 'AB']) f[c] = 999
      }
      const k = s >= 5 ? (s <= 7 ? s - 4 : s - 7) : 0
      f.G = s >= 5 ? { f: `${D('R')}+${12 * k}` } : { f: `${D('R')}` }
      f.X = { f: `IF(E${r}="",0,IFERROR(MATCH(E${r},RO_ID,0),0))` }
      const fmts: Record<string, keyof typeof F> = { G: 'idx', H: 'pct', I: 'num', J: 'num', K: 'num', L: 'num', M: 'num', N: 'num', O: 'idx', P: 'idx', Q: 'idx', R: 'num', S: 'num', T: 'int', U: 'idx', V: 'num', W: 'num', X: 'idx', Y: 'int', AA: 'idx', AB: 'idx' }
      for (const [c, v] of Object.entries(f)) lg.set(r, colNum(c), v, fmts[c], 'calc')
      if (!x && s > 0) lg.ws.getRow(r).hidden = false
    }
  }
  const LGZ = lg.r - 1
  ;[['Rep', 'E'], ['Cat', 'F'], ['Idx', 'G'], ['Credit', 'I'], ['Extras', 'L'], ['Base', 'M'], ['Hold', 'N'], ['Fail', 'P'], ['Rel', 'Q'], ['Forf', 'R'], ['Claw', 'S'], ['Life', 'T'], ['Wo', 'U'], ['WoAmt', 'V'], ['AmMo', 'W']].forEach(([k, c]) => b.name(`LG_${k}`, `${lg.ref}!$${c}$${LG0}:$${c}$${LGZ}`))
  lg.note('Month # counts from 0 (first month of the first fiscal year); 999 = never. Base commission = credit x the rep\'s 100%-attainment rate + kickers + SPIFFs, used for holds, clawbacks and write-offs.')
  lg.ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 6, showGridLines: false }]
  lg.ws.autoFilter = { from: { row: 6, column: 2 }, to: { row: LGZ, column: 28 } }

  // ---------------- Calc ----------------
  const ca = S('Calc')
  addKey(ca, ['actual'])
  ;[[3, 9], [4, 12], [5, 14], [6, 12], [7, 12]].forEach(([c, w]) => (ca.ws.getColumn(c).width = w))
  const keyRows: Record<string, number[]> = {}
  const repRows: Record<string, Record<string, number>> = {}
  const FYR = `$${ML}$6:$${MZ}$6`
  for (const rc of model.reps) {
    const rp = rc.rep, id = rp.id
    ca.section(`${rp.name} · ${rc.plan.name}`)
    const rows: Record<string, number> = {}
    repRows[id] = rows
    const K = (k: string) => rows[k] ?? cur
    let cur = 0
    const add = (key: string, label: string, month: (X: string, m: number, W: string) => string, o: { fmt?: keyof typeof F; style?: 'calc' | 'total' | 'key' | 'sub' | 'muted'; attrs?: Val[]; attrFmt?: (keyof typeof F | null)[]; indent?: number } = {}) => {
      cur = ca.r
      const r = ca.row(label, { attrs: [id, key, ...(o.attrs ?? [])], attrFmt: [null, null, ...(o.attrFmt ?? [])], attrStyle: ['muted', 'muted'], fmt: o.fmt ?? 'num', style: o.style ?? 'calc', indent: o.indent ?? 1,
        month: (X, m) => ({ f: month(X, m, m === 0 ? '' : L(MCOL + m - 1)) }) })
      rows[key] = r
      ;(keyRows[key] ??= []).push(r)
      return r
    }
    const RR = () => `$E$${rows.emp ?? cur}`, PCc = () => `$F$${rows.emp ?? cur}`
    const ro_ = (k: string) => `INDEX(RO_${k},${RR()})`
    const pl_ = (k: string) => `INDEX(PL_${k},${PCc()})`
    add('emp', 'Employed (1 = yes)', (X) => `IF(AND(OR(${ro_('Start')}="",${ro_('Start')}<=${X}$7),OR(${ro_('End')}="",${ro_('End')}>=EOMONTH(${X}$7,-1)+1)),1,0)`, { fmt: 'int', attrs: [{ f: `MATCH($C$${ca.r},RO_ID,0)` }, { f: `INDEX(RO_PlanCol,$E$${ca.r})` }], attrFmt: ['idx', 'idx'] })
    add('k', 'Months since start', (X) => `IF(${ro_('Start')}="",${X}$5-1,(YEAR(${X}$7)-YEAR(${ro_('Start')}))*12+MONTH(${X}$7)-MONTH(${ro_('Start')}))`, { fmt: 'int' })
    add('ramp', 'Ramp factor', (X) => `IF(AND(${ro_('Ramp')}>0,${X}${K('k')}<${ro_('Ramp')}),(${X}${K('k')}+1)/(${ro_('Ramp')}+1),1)`, { fmt: 'pct' })
    add('factor', 'Quota factor (employed x ramp)', (X) => `${X}${K('emp')}*${X}${K('ramp')}`, { fmt: 'pct' })
    for (const j of [1, 2]) {
      const p = `m${j}`
      add(`${p}credit`, `Measure ${j}: credit`, (X) => `IF($E$${cur}="Meetings",SUMIFS(Activity!${X}$${AC0}:${X}$${ACZ},Activity!$C$${AC0}:$C$${ACZ},$C$${cur}),IF($F$${cur}="",0,SUMIFS(LG_Credit,LG_Rep,$C$${cur},LG_Idx,${X}$5-1,LG_Cat,$F$${cur}))+IF($G$${cur}="",0,SUMIFS(LG_Credit,LG_Rep,$C$${cur},LG_Idx,${X}$5-1,LG_Cat,$G$${cur})))`,
        { style: 'sub', attrs: [{ f: ro_(`M${j}Src`) + '&""' }, { f: ro_(`M${j}C1`) + '&""' }, { f: ro_(`M${j}C2`) + '&""' }] })
      add(`${p}cum`, 'Credit year to date', (X, m, W) => (m === 0 ? `${X}${K(`${p}credit`)}` : `IF(MOD(${X}$5-1,12)=0,0,${W}${K(`${p}cum`)})+${X}${K(`${p}credit`)}`), { indent: 2 })
      add(`${p}q`, 'Quota for the fiscal year (prorated)', (X) => `$E$${cur}*SUMIF(${FYR},${X}$6,$${ML}$${K('factor')}:$${MZ}$${K('factor')})/12`, { attrs: [{ f: `N(${ro_(`Q${j}`)})` }], attrFmt: ['num'], indent: 2 })
      add(`${p}tp`, 'Target variable for the fiscal year', (X) => `INDEX(RO_TV,${RR()})*$E$${cur}*SUMIF(${FYR},${X}$6,$${ML}$${K('emp')}:$${MZ}$${K('emp')})/12`, { attrs: [{ f: `N(${ro_(`M${j}W`)})` }], attrFmt: ['pct'], indent: 2 })
      add(`${p}att`, 'Attainment year to date', (X) => `IF(${X}${K(`${p}q`)}>0,${X}${K(`${p}cum`)}/${X}${K(`${p}q`)},0)`, { fmt: 'pct', indent: 2 })
      const att = (X: string) => `${X}${K(`${p}att`)}`
      const curve = (X: string) => Array.from({ length: MAX_TIERS }, (_, t) => `${pl_(`R${t + 1}`)}*MAX(0,MIN(MIN(${att(X)},${pl_('CapEff')}),${pl_(`Hi${t + 1}`)})-${pl_(`Lo${t + 1}`)})`).join('+')
      add(`${p}payF`, 'Payout as % of target (curve)', (X) => `IF(${pl_('F1')}>0,(${curve(X)})/${pl_('F1')},0)`, { fmt: 'pct', indent: 2 })
      add(`${p}ytd`, 'Earned year to date', (X) => `${X}${K(`${p}tp`)}*${X}${K(`${p}payF`)}`, { indent: 2 })
      add(`${p}earned`, `Measure ${j}: earned this month`, (X, m, W) => (m === 0 ? `${X}${K(`${p}ytd`)}` : `${X}${K(`${p}ytd`)}-IF(MOD(${X}$5-1,12)=0,0,${W}${K(`${p}ytd`)})`))
    }
    add('extras', 'Kickers and SPIFFs', (X) => `SUMIFS(LG_Extras,LG_Rep,$C$${cur},LG_Idx,${X}$5-1)`)
    add('disputes', 'Approved dispute adjustments', (X) => `SUMIFS(DS_Amt,DS_Rep,$C$${cur},DS_Status,"Approved",DS_Idx,${X}$5-1)`)
    add('gross', 'Gross commission earned', (X) => `${X}${K('m1earned')}+${X}${K('m2earned')}+${X}${K('extras')}+${X}${K('disputes')}`, { style: 'total', indent: 0 })
    add('holds', 'Less: held until the invoice is paid', (X) => `-SUMIFS(LG_Hold,LG_Rep,$C$${cur},LG_Idx,${X}$5-1)`)
    add('releases', 'Add: holds released (invoice paid)', (X) => `SUMIFS(LG_Hold,LG_Rep,$C$${cur},LG_Rel,${X}$5-1)`)
    add('eligible', 'Eligible for payout', (X) => `${X}${K('gross')}+${X}${K('holds')}+${X}${K('releases')}`, { style: 'total', indent: 0 })
    add('forfeits', 'Memo: forfeited holds (never paid)', (X) => `SUMIFS(LG_Forf,LG_Rep,$C$${cur},LG_Fail,${X}$5-1)`, { style: 'muted' })
    add('claw', 'Memo: clawbacks owed', (X) => `SUMIFS(LG_Claw,LG_Rep,$C$${cur},LG_Fail,${X}$5-1)`, { style: 'muted' })
    add('flag', 'Statement month (1 = yes)', (X) => `IF(${ro_('Freq')}="Quarterly",IF(MOD(${X}$5,3)=0,1,0),1)`, { fmt: 'int' })
    add('acc', 'Eligible accumulated this period', (X, m, W) => (m === 0 ? `${X}${K('eligible')}` : `IF(${W}${K('flag')}=1,0,${W}${K('acc')})+${X}${K('eligible')}`))
    add('accOpen', 'Carried to next statement', (X) => `IF(${X}${K('flag')}=1,0,${X}${K('acc')})`, { style: 'muted' })
    add('payable', 'Payable on this statement', (X) => `IF(${X}${K('flag')}=1,${X}${K('acc')},0)`)
    add('active', 'Draw period (1 = yes)', (X) => `IF(AND(${ro_('DrawType')}<>"None",${X}${K('emp')}=1,${X}${K('k')}>=0,${X}${K('k')}<N(${ro_('DrawM')})),1,0)`, { fmt: 'int' })
    add('topUp', 'Add: draw top-up', (X) => `IF(AND(${X}${K('flag')}=1,${X}${K('active')}=1),MAX(0,N(${ro_('DrawAmt')})*IF(${ro_('Freq')}="Quarterly",3,1)-${X}${K('payable')}),0)`)
    add('capacity', 'Recovery capacity', (X) => `IF(AND(${X}${K('flag')}=1,${X}${K('active')}=0),RecCap*MAX(0,${X}${K('payable')}),0)`, { style: 'muted' })
    add('recCb', 'Less: clawbacks recovered', (X, m, W) => `MIN(${m ? `${W}${cur + 1}+` : ''}${X}${K('claw')},${X}${K('capacity')})`)
    add('cbBal', 'Clawback balance owed by rep', (X, m, W) => `${m ? `${W}${K('cbBal')}+` : ''}${X}${K('claw')}-${X}${K('recCb')}`, { style: 'muted' })
    add('recDraw', 'Less: draw recovered', (X, m, W) => (m ? `MIN(${W}${cur + 3},${X}${K('capacity')}-${X}${K('recCb')})` : '0'))
    add('topUpR', 'Memo: recoverable draw advanced', (X) => `IF(${ro_('DrawType')}="Recoverable",${X}${K('topUp')},0)`, { style: 'muted' })
    add('topUpNR', 'Memo: guarantee (non-recoverable draw)', (X) => `IF(${ro_('DrawType')}="Non-recoverable",${X}${K('topUp')},0)`, { style: 'muted' })
    add('dbBal', 'Draw balance owed by rep', (X, m, W) => `${m ? `${W}${K('dbBal')}+` : ''}${X}${K('topUpR')}-${X}${K('recDraw')}`, { style: 'muted' })
    add('statement', 'Net statement', (X) => `IF(${X}${K('flag')}=1,${X}${K('payable')}+${X}${K('topUp')}-${X}${K('recCb')}-${X}${K('recDraw')},0)`, { style: 'total', indent: 0 })
    add('cash', 'Paid through payroll', (X) => `IF(${X}$5>PayLag,INDEX($${ML}$${K('statement')}:$${MZ}$${K('statement')},1,${X}$5-PayLag),0)`, { style: 'key', indent: 0 })
    const s1 = `$E$${K('m1credit')}`, s2 = `$E$${K('m2credit')}`
    add('capA', 'ASC 340-40: capitalized, new and expansion', (X) => `IF(AND(${ro_('Cap')}="Yes",AmortA>12),(IF(AND(${s1}<>"Renewal ACV",${s1}<>"Meetings"),${X}${K('m1earned')},0)+IF(AND(${s2}<>"Renewal ACV",${s2}<>"Meetings"),${X}${K('m2earned')},0)+${X}${K('extras')})*(1+Tax),0)`, { style: 'muted' })
    add('capB', 'ASC 340-40: capitalized, renewals', (X) => `IF(AND(${ro_('Cap')}="Yes",AmortB>12),(IF(${s1}="Renewal ACV",${X}${K('m1earned')},0)+IF(${s2}="Renewal ACV",${X}${K('m2earned')},0))*(1+Tax),0)`, { style: 'muted' })
  }
  const CAZ = ca.r - 1
  shadeActuals(ca, 10, CAZ)
  ca.ws.views = [{ state: 'frozen', xSplit: 7, ySplit: 7, showGridLines: false }]
  // hide helper attribute columns detail but keep visible for audit
  const sumKey = (key: string, X: string) => `SUMIF(Calc!$D$10:$D$${CAZ},"${key}",Calc!${X}$10:${X}$${CAZ})`

  // ---------------- ASC 340-40 ----------------
  const as = S('ASC 340-40')
  addKey(as, ['link', 'actual'])
  as.ws.getColumn(3).width = 4; as.ws.getColumn(4).width = 12
  const ascRows: Record<string, number> = {}
  const aRow = (key: string, label: string, month: (X: string, m: number, W: string) => string, o: { style?: 'calc' | 'total' | 'key' | 'link' | 'muted'; indent?: number; fmt?: keyof typeof F } = {}) => {
    const r = as.row(label, { attrs: [null, key], attrStyle: [null, 'muted'], fmt: o.fmt ?? 'num', style: o.style ?? 'calc', indent: o.indent ?? 1, month: (X, m) => ({ f: month(X, m, m ? L(MCOL + m - 1) : '') }) })
    ascRows[key] = r
    return r
  }
  const A = (k: string) => ascRows[k]
  as.section('Commission cost')
  aRow('gross', 'Gross commissions earned', (X) => sumKey('gross', X), { style: 'link' })
  aRow('withTax', 'Commissions incl. employer taxes', (X) => `${X}${A('gross')}*(1+Tax)`)
  aRow('capA', 'Capitalized: new and expansion', (X) => sumKey('capA', X), { style: 'link' })
  aRow('capB', 'Capitalized: renewals', (X) => sumKey('capB', X), { style: 'link' })
  aRow('expensed', 'Expensed as incurred', (X) => `${X}${A('withTax')}-${X}${A('capA')}-${X}${A('capB')}`, { style: 'total', indent: 0 })
  as.section('Commission expense (P&L)')
  aRow('expensed2', 'Expensed as incurred', (X) => `${X}${A('expensed')}`)
  aRow('amA', 'Amortization: new and expansion', (X) => `IF(AmortA>12,SUMPRODUCT(($${ML}$5:$${MZ}$5<=${X}$5)*($${ML}$5:$${MZ}$5>${X}$5-AmortA)*$${ML}$${A('capA')}:$${MZ}$${A('capA')})/AmortA,0)`)
  aRow('amB', 'Amortization: renewals', (X) => `IF(AmortB>12,SUMPRODUCT(($${ML}$5:$${MZ}$5<=${X}$5)*($${ML}$5:$${MZ}$5>${X}$5-AmortB)*$${ML}$${A('capB')}:$${MZ}$${A('capB')})/AmortB,0)`)
  aRow('reduce', 'Less: amortization stopped on ended contracts', (X) => `-SUMPRODUCT((LG_Wo<${X}$5-1)*(LG_Idx+LG_Life-1>=${X}$5-1)*LG_AmMo)`)
  aRow('wo', 'Write-offs: contracts cancelled or never paid', (X) => `SUMIFS(LG_WoAmt,LG_Wo,${X}$5-1)`)
  aRow('nr', 'Draw guarantees (non-recoverable), incl. taxes', (X) => `${sumKey('topUpNR', X)}*(1+Tax)`)
  aRow('claw', 'Less: clawbacks', (X) => `-${sumKey('claw', X)}`)
  aRow('forf', 'Less: forfeited holds', (X) => `-${sumKey('forfeits', X)}`)
  aRow('expense', 'Commission expense', (X) => `${X}${A('expensed2')}+${X}${A('amA')}+${X}${A('amB')}+${X}${A('reduce')}+${X}${A('wo')}+${X}${A('nr')}+${X}${A('claw')}+${X}${A('forf')}`, { style: 'key', indent: 0 })
  as.section('Deferred commissions (balance sheet asset)')
  aRow('open', 'Opening balance', (_X, m, W) => (m ? `${W}${as.r + 3}` : '0'))
  aRow('capT', 'Add: capitalized', (X) => `${X}${A('capA')}+${X}${A('capB')}`)
  aRow('amT', 'Less: amortization', (X) => `-(${X}${A('amA')}+${X}${A('amB')}+${X}${A('reduce')})`)
  aRow('woT', 'Less: write-offs', (X) => `-${X}${A('wo')}`)
  aRow('close', 'Closing deferred commissions', (X) => `${X}${A('open')}+${X}${A('capT')}+${X}${A('amT')}+${X}${A('woT')}`, { style: 'key', indent: 0 })
  as.section('Cash and accrued commissions (before employer taxes)')
  aRow('cash', 'Commissions paid (cash)', (X) => sumKey('cash', X), { style: 'link' })
  aRow('cost', 'Commission cost before taxes and capitalization', (X) => `${sumKey('gross', X)}-${sumKey('forfeits', X)}-${sumKey('claw', X)}+${sumKey('topUpNR', X)}`)
  aRow('cr', 'Clawbacks owed by reps (net)', (X) => `${sumKey('claw', X)}-${sumKey('recCb', X)}`, { style: 'muted' })
  aRow('dr', 'Recoverable draws owed by reps (net)', (X) => `${sumKey('topUpR', X)}-${sumKey('recDraw', X)}`, { style: 'muted' })
  aRow('accrued', 'Accrued commissions payable', (X) => `SUM($${ML}${A('cost')}:${X}${A('cost')})-SUM($${ML}${A('cash')}:${X}${A('cash')})+SUM($${ML}${A('cr')}:${X}${A('cr')})+SUM($${ML}${A('dr')}:${X}${A('dr')})`, { style: 'key', indent: 0 })
  aRow('accrued2', 'Check: held + carried + statements not yet paid', () => '0', { style: 'muted' })
  // statement totals row is added after so we can reference it; rebuild the check row formula once known
  const stmtRow = aRow('stmt', 'Statements issued', (X) => sumKey('statement', X), { style: 'muted' })
  for (let m = 0; m < N; m++) {
    const X = L(MCOL + m)
    as.set(A('accrued2'), MCOL + m, { f: `${sumHolds(X)}+${sumKey('accOpen', X)}+SUM($${ML}${stmtRow}:${X}${stmtRow})-SUM($${ML}${A('cash')}:${X}${A('cash')})` }, 'num', 'muted')
  }
  aRow('accDiff', 'Difference (should be zero)', (X) => `ROUND(${X}${A('accrued')}-${X}${A('accrued2')},2)`, { style: 'muted' })
  function sumHolds(X: string) { return `SUMPRODUCT((Calc!$D$10:$D$${CAZ}="holds")*(-Calc!$${ML}$10:${X}$${CAZ}))-SUMPRODUCT((Calc!$D$10:$D$${CAZ}="releases")*Calc!$${ML}$10:${X}$${CAZ})-SUMPRODUCT((Calc!$D$10:$D$${CAZ}="forfeits")*Calc!$${ML}$10:${X}$${CAZ})` }
  shadeActuals(as, 10, as.r - 1)
  as.ws.views = [{ state: 'frozen', xSplit: 7, ySplit: 7, showGridLines: false }]
  as.ws.getColumn(5).hidden = false

  // ---------------- Summary ----------------
  const sm = S('Summary')
  addKey(sm, ['link'])
  const fyS = (row: number) => `SUMPRODUCT((Calc!$${ML}$6:$${MZ}$6=FirstFY)*Calc!$${ML}$${row}:$${MZ}$${row})`
  const fyE = (row: number) => `INDEX(Calc!$${ML}$${row}:$${MZ}$${row},1,12)`
  sm.r = 6
  sm.section('Fiscal year results by rep', 15)
  sm.heads(['Role', 'Plan', 'Quota (measure 1)', 'Credit', 'Attainment', 'Target variable', 'Earned', '% of target', 'Effective rate', 'Base salary', 'Clawbacks', 'Paid in cash'], 3, 'Rep')
  ;[10, 22, 13, 13, 11, 12, 12, 11, 11, 12, 11, 12].forEach((w, i) => (sm.ws.getColumn(3 + i).width = w))
  const SM0 = sm.r
  for (const rc of model.reps) {
    const rr = repRows[rc.rep.id]
    const r = sm.r++
    sm.set(r, 2, rc.rep.name, undefined, 'label')
    const vals: [Val, keyof typeof F | undefined][] = [
      [{ f: `INDEX(PL_Role,INDEX(RO_PlanCol,MATCH("${rc.rep.id}",RO_ID,0)))&""` }, undefined],
      [{ f: `INDEX(PL_Name,INDEX(RO_PlanCol,MATCH("${rc.rep.id}",RO_ID,0)))&""` }, undefined],
      [{ f: fyE(rr.m1q) }, 'num'], [{ f: fyS(rr.m1credit) }, 'num'], [{ f: `IF(E${r}>0,F${r}/E${r},0)` }, 'pct'],
      [{ f: `${fyE(rr.m1tp)}+${fyE(rr.m2tp)}` }, 'num'], [{ f: fyS(rr.gross) }, 'num'], [{ f: `IF(H${r}>0,I${r}/H${r},0)` }, 'pct'],
      [{ f: `IF(AND(F${r}>0,$E$${r}<>"",$C$${r}<>"SDR"),I${r}/F${r},0)` }, 'pct'],
      [{ f: `INDEX(RO_OTE,MATCH("${rc.rep.id}",RO_ID,0))*(1-INDEX(RO_Var,MATCH("${rc.rep.id}",RO_ID,0)))*${fyS(rr.emp)}/12` }, 'num'],
      [{ f: fyS(rr.claw) }, 'num'], [{ f: fyS(rr.cash) }, 'num'],
    ]
    vals.forEach(([v, f], k) => sm.set(r, 3 + k, v, f, 'link'))
  }
  const SMZ = sm.r - 1
  const tot = sm.row('Total', { style: 'total', attrs: [null, null, null, null, null, { f: `SUM(H${SM0}:H${SMZ})` }, { f: `SUM(I${SM0}:I${SMZ})` }, { f: `IF(H${sm.r}>0,I${sm.r}/H${sm.r},0)` }, null, { f: `SUM(L${SM0}:L${SMZ})` }, { f: `SUM(M${SM0}:M${SMZ})` }, { f: `SUM(N${SM0}:N${SMZ})` }], attrFmt: [null, null, null, null, null, 'num', 'num', 'pct', null, 'num', 'num', 'num'] })
  sm.section('Company KPIs', 15)
  const dealsFY = (types: string[]) => types.map((t) => `SUMPRODUCT((Deals!$E$${D0}:$E$${DZ}="${t}")*(INT(Deals!$R$${D0}:$R$${DZ}/12)=0)*(Deals!$R$${D0}:$R$${DZ}<999)*N(+Deals!$L$${D0}:$L$${DZ}))`).join('+')
  const kpi = (label: string, f: string, fmt: keyof typeof F, note: string, style: 'calc' | 'key' = 'calc') => sm.row(label, { attrs: [{ f }, note], attrFmt: [fmt, null], attrStyle: [style, 'muted'], indent: 1 })
  const rNew = kpi('New and expansion ACV booked', dealsFY(['New', 'Expansion']), 'num', 'Closed-won New + Expansion deals in the fiscal year')
  kpi('Renewal ACV booked', dealsFY(['Renewal']), 'num', 'Closed-won renewals in the fiscal year')
  kpi('Variable comp earned', `I${tot}`, 'num', 'All roles')
  kpi('Payout as % of target variable', `J${tot}`, 'pct', 'Above 100% means the team beat plan overall or accelerators are rich', 'key')
  const salesRoles = `((C${SM0}:C${SMZ}="AE")+(C${SM0}:C${SMZ}="SDR")+(C${SM0}:C${SMZ}="Manager"))`
  kpi('Cost of sales (AE, SDR, manager pay / new ACV)', `IF(C${rNew}>0,SUMPRODUCT(${salesRoles}*(L${SM0}:L${SMZ}+I${SM0}:I${SMZ}))/C${rNew},0)`, 'pct', 'Base + variable for quota sellers and their manager, over New + Expansion ACV', 'key')
  kpi('AE effective commission rate', `IFERROR(SUMPRODUCT((C${SM0}:C${SMZ}="AE")*I${SM0}:I${SMZ})/SUMPRODUCT((C${SM0}:C${SMZ}="AE")*F${SM0}:F${SMZ}),0)`, 'pct', 'AE variable earned / AE credited ACV')
  const qr = `(C${SM0}:C${SMZ}<>"Manager")*(E${SM0}:E${SMZ}>0)`
  kpi('Reps at or above quota', `IFERROR(SUMPRODUCT(${qr}*(G${SM0}:G${SMZ}>=1))/SUMPRODUCT(${qr}),0)`, 'pct', 'Quota-carrying reps, excluding managers', 'key')
  kpi('AE quota to OTE', `IFERROR(SUMPRODUCT((C${SM0}:C${SMZ}="AE")*E${SM0}:E${SMZ})/SUMPRODUCT((C${SM0}:C${SMZ}="AE")*(L${SM0}:L${SMZ}+H${SM0}:H${SMZ})),0)`, 'mult', 'Prorated quota over prorated OTE; 4x to 5x is the usual floor once the motion works')
  kpi('Commission expense (P&L)', `SUMPRODUCT(('ASC 340-40'!$${ML}$6:$${MZ}$6=FirstFY)*'ASC 340-40'!$${ML}$${A('expense')}:$${MZ}$${A('expense')})`, 'num', 'After ASC 340-40 capitalization and amortization')
  kpi('Commissions paid (cash)', `SUMPRODUCT(('ASC 340-40'!$${ML}$6:$${MZ}$6=FirstFY)*'ASC 340-40'!$${ML}$${A('cash')}:$${MZ}$${A('cash')})`, 'num', 'Statements paid through payroll in the fiscal year')
  kpi('Deferred commissions at year end', `INDEX('ASC 340-40'!$${ML}$${A('close')}:$${MZ}$${A('close')},1,12)`, 'num', 'Balance sheet asset')
  sm.section('Attainment distribution (quota-carrying reps)', 15)
  sm.heads(['Reps', 'Share'], 3, 'Band')
  const bands: [string, string][] = [['Below 50%', '(G{a}<0.5)'], ['50% to 100%', '(G{a}>=0.5)*(G{a}<1)'], ['100% to 150%', '(G{a}>=1)*(G{a}<1.5)'], ['150% and above', '(G{a}>=1.5)']]
  const B0 = sm.r
  for (const [label, cond] of bands) {
    const c = cond.replace(/\{a\}/g, `${SM0}:G${SMZ}`).replace(/G(\d+):G(\d+)/g, 'G$1:G$2')
    sm.row(label, { attrs: [{ f: `SUMPRODUCT(${qr}*${c})` }, { f: `IFERROR(C${sm.r}/SUM(C$${B0}:C$${B0 + 3}),0)` }], attrFmt: ['int', 'pct'], indent: 1 })
  }
  sm.ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 7, showGridLines: false }]

  // ---------------- Statements ----------------
  const sts = S('Statements')
  addKey(sts, ['link'])
  ;[10, 26, 11, 11, 16, 12, 12, 13, 12, 12, 24].forEach((w, i) => (sts.ws.getColumn(3 + i).width = w))
  sts.r = 6
  const ledgerRowsOf = new Map<string, number[]>()
  model.lines.forEach((l, i) => { if (l.rep && (l.credit || l.extras)) { const a = ledgerRowsOf.get(l.rep) ?? []; a.push(LG0 + i); ledgerRowsOf.set(l.rep, a) } })
  for (const rc of model.reps) {
    const sr = SM0 + model.reps.indexOf(rc)
    sts.section(`${rc.rep.name} · ${rc.plan.name} · Fiscal ${inp.setup.firstFY}`, 13)
    sts.row('Target variable / earned / % of target', { attrs: [{ f: `Summary!H${sr}` }, { f: `Summary!I${sr}` }, { f: `Summary!J${sr}` }], attrFmt: ['num', 'num', 'pct'], attrStyle: ['link', 'link', 'link'], indent: 1 })
    sts.row('Quota / credit / attainment', { attrs: [{ f: `Summary!E${sr}` }, { f: `Summary!F${sr}` }, { f: `Summary!G${sr}` }], attrFmt: ['num', 'num', 'pct'], attrStyle: ['link', 'link', 'link'], indent: 1 })
    sts.row('Clawbacks / paid in cash', { attrs: [{ f: `Summary!M${sr}` }, { f: `Summary!N${sr}` }], attrFmt: ['num', 'num'], attrStyle: ['link', 'link'], indent: 1 })
    const rows = ledgerRowsOf.get(rc.rep.id) ?? []
    if (rows.length) {
      sts.heads(['Deal', 'Customer', 'Type', 'Close', 'Credit line', 'Credit', 'Kicker + SPIFF', 'Base commission', 'Held', 'Clawback', 'Status'], 3)
      for (const lr of rows) {
        const dr = `Ledger!$C$${lr}`
        const r = sts.r++
        const v: [Val, keyof typeof F | undefined][] = [
          [{ f: `INDEX(Deals!$C:$C,${dr})` }, undefined], [{ f: `INDEX(Deals!$D:$D,${dr})` }, undefined], [{ f: `INDEX(Deals!$E:$E,${dr})` }, undefined], [{ f: `INDEX(Deals!$G:$G,${dr})` }, 'dateLong'],
          [{ f: `Ledger!$D$${lr}` }, undefined], [{ f: `Ledger!$I$${lr}` }, 'num'], [{ f: `Ledger!$L$${lr}` }, 'num'], [{ f: `Ledger!$M$${lr}` }, 'num'], [{ f: `Ledger!$N$${lr}` }, 'num'], [{ f: `Ledger!$S$${lr}` }, 'num'],
          [{ f: `IF(Ledger!$S$${lr}>0,"Clawed back",IF(Ledger!$P$${lr}<>999,"Ended",IF(Ledger!$G$${lr}>AsOfIdx,"Future credit",IF(Ledger!$Q$${lr}=999,IF(Ledger!$N$${lr}>0,"Held: invoice unpaid","Paid"),IF(Ledger!$Q$${lr}>AsOfIdx,"Held: release expected","Paid")))))` }, undefined],
        ]
        v.forEach(([x, f], k) => sts.set(r, 3 + k, x, f, 'link'))
      }
    }
    sts.blank()
  }

  // ---------------- Scenarios ----------------
  const sc = S('Scenarios')
  addKey(sc)
  ;[16, 14, 14, 14, 14, 14, 14].forEach((w, i) => (sc.ws.getColumn(3 + i).width = w))
  sc.r = 6
  sc.section('AE payout curve scenarios on the same deals', 9)
  sc.heads(['Variable earned', '% of target', 'Cost of sales', 'AE effective rate', 'Reps at quota', 'Commission expense'], 3, 'Scenario')
  for (const s of runScenarios(inp)) {
    sc.row(s.name, { attrs: [s.k.variable, s.k.payoutPct, s.k.costOfSales, s.k.aeEffRate, s.k.atQuota, s.k.expense], attrFmt: ['num', 'pct', 'pct', 'pct', 'pct', 'num'], indent: 1 })
  }
  sc.note('Values from the web app at download. Change scenario curves on the Scenarios page of the app and download again.')
  sc.section('Scenario curves (AE plans)', 9)
  sc.heads(['Tiers (from: multiplier)', 'Cap', 'Multi-year kicker', 'Prepay kicker'], 3, 'Scenario')
  for (const s of inp.scenarios) sc.row(s.name, { attrs: [s.tiers.map((t) => `${Math.round(t.from * 100)}%: ${t.mult}x`).join(' · '), s.cap ? `${Math.round(s.cap * 100)}%` : 'Uncapped', s.multiYearKicker, s.prepayKicker], attrFmt: [null, null, 'pct', 'pct'], indent: 1 })

  // ---------------- Checks ----------------
  const ck = S('Checks')
  addKey(ck)
  ck.ws.getColumn(3).width = 14; ck.ws.getColumn(4).width = 12; ck.ws.getColumn(5).width = 60
  ck.r = 6
  ck.heads(['Value', 'Status', 'What it checks'], 3, 'Check')
  const check = (label: string, value: string, ok: string, what: string, fmt: keyof typeof F = 'num2') => {
    const r = ck.row(label, { attrs: [{ f: value }, null, what], attrFmt: [fmt, null, null], attrStyle: ['calc', 'sub', 'muted'], indent: 1 })
    ck.set(r, 4, { f: `IF(${ok.replace(/\{v\}/g, `C${r}`)},"OK","CHECK")` }, undefined, 'sub')
    return r
  }
  check('Accrued commissions tie out two ways', `MAX(MAX('ASC 340-40'!$${ML}$${A('accDiff')}:$${MZ}$${A('accDiff')}),-MIN('ASC 340-40'!$${ML}$${A('accDiff')}:$${MZ}$${A('accDiff')}))`, '{v}<1', 'Costs less cash plus amounts owed by reps = holds + carried amounts + unpaid statements')
  check('Deferred commission asset never negative', `MIN('ASC 340-40'!$${ML}$${A('close')}:$${MZ}$${A('close')})`, '{v}>-1', 'Amortization and write-offs never exceed what was capitalized', 'num')
  check('Measure weights add to 100% in every plan', `SUMPRODUCT((PL_ID<>"")*(ABS(N(+PL_M1W)+N(+PL_M2W)-1)>0.000001))`, '{v}=0', 'Count of plans whose measure weights do not add to 100%', 'int')
  check('Every deal owner is on the roster', `SUMPRODUCT((Deals!$C$${D0}:$C$${DZ}<>"")*(COUNTIF(RO_ID,Deals!$H$${D0}:$H$${DZ})=0))`, '{v}=0', 'Deals whose owner ID is not on the Roster tab', 'int')
  check('Splits are between 0% and 100% and name a partner', `SUMPRODUCT((Deals!$C$${D0}:$C$${DZ}<>"")*(((N(+Deals!$J$${D0}:$J$${DZ})<0)+(N(+Deals!$J$${D0}:$J$${DZ})>1)+((N(+Deals!$J$${D0}:$J$${DZ})>0)*(Deals!$I$${D0}:$I$${DZ}="")))>0))`, '{v}=0', 'Deals with an invalid split', 'int')
  check('Every rep has a plan', `SUMPRODUCT((RO_ID<>"")*(RO_PlanCol=0))`, '{v}=0', 'Reps whose plan ID is not on the Plans tab', 'int')
  check('Statements reconcile to the ledger', `ROUND(SUM('ASC 340-40'!$${ML}$${A('gross')}:$${MZ}$${A('gross')})-SUMPRODUCT((Calc!$D$10:$D$${CAZ}="gross")*Calc!$${ML}$10:$${MZ}$${CAZ}),2)`, 'ABS({v})<1', 'Company gross commissions equal the sum of rep calculations')
  const ckz = ck.r - 1
  ck.ws.addConditionalFormatting({ ref: `D7:D${ckz}`, rules: [
    { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"OK"'], style: { font: { color: { argb: 'FF1E6B3A' }, bold: true } } },
    { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"CHECK"'], style: { font: { color: { argb: 'FF9B1C1C' }, bold: true } } },
  ] })

  // ---------------- Cover ----------------
  buildCover(b, inp, ck, defs, model, companyKpis(inp, model))

  for (const ws of wb.worksheets) ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
  return wb
}

function colNum(c: string) { let n = 0; for (const ch of c) n = n * 26 + (ch.charCodeAt(0) - 64); return n }

function buildCover(b: Book, inp: Inputs, ck: Sheet, defs: [string, string, string, boolean, string][], _m: Model, _k: ReturnType<typeof companyKpis>) {
  const cv = b.sheets.get('Cover')!
  const ws = cv.ws
  ws.getColumn(2).width = 30; ws.getColumn(3).width = 96
  cv.set(3, 2, `${inp.setup.company} · Contents and conventions`, undefined, 'subtitle')
  cv.set(5, 2, inp.setup.company, undefined, 'sub')
  cv.set(5, 3, 'Sales variable compensation: plans, crediting, payouts, rep statements and ASC 340-40 commission accounting.')
  cv.set(6, 2, 'Model checks')
  const c6 = cv.set(6, 3, { f: `IF(COUNTIF(Checks!$D:$D,"CHECK")=0,"All checks pass","Review the Checks tab")` }, undefined, 'sub')
  c6.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF1E6B3A' } }
  cv.set(7, 2, 'How it flows'); cv.set(7, 3, 'Plans + Roster + Deals → Ledger (credit lines) → Calc (attainment, payout curve, holds, clawbacks, draws) → Statements, Summary, ASC 340-40')
  cv.set(8, 2, 'Actuals'); cv.set(8, 3, { f: `"Months through "&TEXT(AsOf,"mmm-yy")&" are actuals (shaded green); later months are forecast."` })
  cv.set(9, 2, 'Currency'); cv.set(9, 3, `${inp.setup.currency}, whole units. Fiscal year = calendar year.`)
  cv.r = 10
  cv.section('Conventions', 3)
  const conv: [string, string, 'input' | 'calc' | 'link' | 'key' | 'total' | 'muted'][] = [
    ['1,250', 'Input: blue on light yellow. Change these.', 'input'], ['1,250', 'Formula: black. Do not overwrite.', 'calc'], ['1,250', 'Link: green, pulled from another tab.', 'link'],
    ['1,250', 'Subtotal: bold with a thin navy rule above.', 'total'], ['1,250', 'Key total: bold navy, thin rule above and double rule below.', 'key'], ['Note', 'Notes and memo lines: grey italic.', 'muted'],
  ]
  for (const [v, t, s] of conv) { const r = cv.r++; const c = cv.set(r, 2, v, undefined, s); c.alignment = { horizontal: 'right' }; cv.set(r, 3, t) }
  { const r = cv.r++; const c = cv.set(r, 2, 'Actual month'); c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3EFE6' } }; c.font = { name: 'Arial', size: 10 }; cv.set(r, 3, 'Monthly tabs shade closed months green, with a green rule after the as-of month.') }
  { const r = cv.r++; cv.set(r, 2, '(1,250)'); cv.ws.getCell(r, 2).alignment = { horizontal: 'right' }; cv.set(r, 3, 'Negatives in brackets; zero shows as a dash.') }
  cv.section('Contents', 3)
  for (const [name, title, sub] of defs) {
    if (name === 'Cover') continue
    const r = cv.r++
    const c = ws.getCell(r, 2)
    c.value = { text: name, hyperlink: `#'${name}'!A1` }
    c.font = { name: 'Arial', size: 10, color: { argb: 'FF1F4E79' }, underline: true }
    cv.set(r, 3, `${title}: ${sub}`)
  }
  cv.r++
  cv.set(cv.r, 2, 'Illustrative model. All companies, people and figures are fictional.', undefined, 'muted')
  void ck; void NAVY; void GREY; void R_PER; void applyStyle; void CATEGORIES
}
