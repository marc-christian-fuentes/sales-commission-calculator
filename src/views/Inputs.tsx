// Input pages: setup, plans, roster, deals, SPIFFs, SDR activity, disputes.
import { useState } from 'react'
import { EditTable, newId, Seg, type Col } from '../components'
import { fmt } from '../format'
import { monthLabel } from '../model/dates'
import { payoutAt, type Model } from '../model/engine'
import { CLAWBACK_METHODS, CREDIT_BASES, DEAL_TYPES, DISPUTE_STATUS, DRAW_TYPES, MAX_TIERS, N_MONTHS, PAY_FREQS, PRODUCTS, REGIONS, ROLES, SOURCES, type Deal, type Dispute, type Plan, type Rep, type Spiff } from '../model/types'
import { useStore, useUpdate } from '../store'
import { Badge, Card, DateIn, NumIn, Page, SelectIn, TextIn } from '../ui'

export function SetupView() {
  const s = useStore((x) => x.inputs.setup), up = useUpdate()
  const set = <K extends keyof typeof s>(k: K, v: (typeof s)[K]) => up((d) => { d.setup[k] = v })
  return (
    <Page title="Setup" sub="Timing, payroll and accounting settings that apply to every plan." kind="input">
      <Card title="Company and timing">
        <div className="form-grid">
          <label>Company<TextIn value={s.company} onChange={(v) => set('company', v)} /></label>
          <label>First fiscal year<NumIn value={s.firstFY} f="year" onChange={(v) => v && set('firstFY', v)} /></label>
          <label>As-of date<DateIn value={s.asOf} onChange={(v) => set('asOf', v)} /></label>
          <label>Payout lag (months after statement)<NumIn value={s.payLag} f="int" onChange={(v) => set('payLag', Math.max(0, Math.round(v ?? 0)))} /></label>
        </div>
        <p className="note">The model runs 24 months from January of the first fiscal year. Months up to the as-of date are actuals. An unpaid invoice still inside its clawback window is assumed collected the month after the as-of date.</p>
      </Card>
      <Card title="Payroll, recovery and disputes">
        <div className="form-grid">
          <label>Employer payroll tax on commissions<NumIn value={s.payrollTaxPct} f="pct" onChange={(v) => set('payrollTaxPct', v ?? 0)} /></label>
          <label>Recovery cap (share of a statement)<NumIn value={s.recoveryCap} f="pct" onChange={(v) => set('recoveryCap', Math.min(1, Math.max(0, v ?? 0)))} /></label>
          <label>Dispute window (days)<NumIn value={s.disputeDays} f="int" onChange={(v) => set('disputeDays', Math.round(v ?? 30))} /></label>
        </div>
        <p className="note">Clawbacks and recoverable draws are taken from later statements, at most this share of each statement, and carried forward until recovered.</p>
      </Card>
      <Card title="ASC 340-40 (costs to obtain a contract)">
        <div className="form-grid">
          <label>Amortization, new and expansion (months)<NumIn value={s.amortMonths} f="int" onChange={(v) => set('amortMonths', Math.round(v ?? 48))} /></label>
          <label>Amortization, renewals (months)<NumIn value={s.renewalAmortMonths} f="int" onChange={(v) => set('renewalAmortMonths', Math.round(v ?? 12))} /></label>
        </div>
        <p className="note">Commissions on plans marked "capitalize" become a deferred commission asset, amortized straight-line from the month earned. Use the initial contract term when renewal commissions are commensurate with new ones; otherwise use the expected customer life (often 36 to 60 months). Twelve months or less applies the practical expedient: the cost is expensed when incurred.</p>
      </Card>
    </Page>
  )
}

function PlanCard({ p, idx }: { p: Plan; idx: number }) {
  const up = useUpdate()
  const set = (fn: (x: Plan) => void) => up((d) => fn(d.plans[idx]))
  const wsum = p.measures.reduce((s, m) => s + m.weight, 0)
  return (
    <Card title={`${p.name}`} className="plan-card">
      <div className="form-grid">
        <label>Plan name<TextIn value={p.name} onChange={(v) => set((x) => { x.name = v })} /></label>
        <label>Role<SelectIn value={p.role} options={ROLES} onChange={(v) => set((x) => { x.role = v as Plan['role'] })} /></label>
        <label>OTE<NumIn value={p.ote} f="cur" onChange={(v) => set((x) => { x.ote = v ?? 0 })} /></label>
        <label>Variable share of OTE<NumIn value={p.variablePct} f="pct" onChange={(v) => set((x) => { x.variablePct = v ?? 0 })} /></label>
        <label>Pay frequency<SelectIn value={p.payFreq} options={PAY_FREQS} onChange={(v) => set((x) => { x.payFreq = v as Plan['payFreq'] })} /></label>
        <label>Credit basis<SelectIn value={p.creditBasis} options={CREDIT_BASES} onChange={(v) => set((x) => { x.creditBasis = v as Plan['creditBasis'] })} /></label>
        <label>Attainment cap (blank = uncapped)<NumIn value={p.cap} f="pct" allowBlank onChange={(v) => set((x) => { x.cap = v })} /></label>
        <label>Multi-year kicker (% of ACV per extra year)<NumIn value={p.multiYearKicker} f="pct" onChange={(v) => set((x) => { x.multiYearKicker = v ?? 0 })} /></label>
        <label>Prepay kicker (% of ACV)<NumIn value={p.prepayKicker} f="pct" onChange={(v) => set((x) => { x.prepayKicker = v ?? 0 })} /></label>
        <label>Paid at signing (rest when invoice is paid)<NumIn value={p.paidAtSigning} f="pct" onChange={(v) => set((x) => { x.paidAtSigning = Math.min(1, Math.max(0, v ?? 1)) })} /></label>
        <label>Clawback window (months)<NumIn value={p.clawbackMonths} f="int" onChange={(v) => set((x) => { x.clawbackMonths = Math.max(0, Math.round(v ?? 0)) })} /></label>
        <label>Clawback method<SelectIn value={p.clawbackMethod} options={CLAWBACK_METHODS} onChange={(v) => set((x) => { x.clawbackMethod = v as Plan['clawbackMethod'] })} /></label>
      </div>
      <div className="flags">
        <label className="chk"><input type="checkbox" checked={p.stepUpCredit} onChange={(e) => set((x) => { x.stepUpCredit = e.target.checked })} />Credit ramp-deal step-ups at each anniversary</label>
        <label className="chk"><input type="checkbox" checked={p.capitalize} onChange={(e) => set((x) => { x.capitalize = e.target.checked })} />Capitalize under ASC 340-40</label>
      </div>
      <div className="grid2" style={{ marginTop: 16 }}>
        <div>
          <h3 className="h3">Measures {Math.abs(wsum - 1) > 1e-6 && <Badge ok={false}>weights add to {fmt(wsum, 'pct')}</Badge>}</h3>
          <table className="tbl form">
            <thead><tr><th>Paid on</th><th>Weight</th><th>Default quota</th><th /></tr></thead>
            <tbody>
              {p.measures.map((m, j) => (
                <tr key={j}>
                  <td><SelectIn value={m.source} options={SOURCES} onChange={(v) => set((x) => { x.measures[j].source = v as typeof m.source })} /></td>
                  <td><NumIn value={m.weight} f="pct" onChange={(v) => set((x) => { x.measures[j].weight = v ?? 0 })} /></td>
                  <td><NumIn value={m.quota} f="num" onChange={(v) => set((x) => { x.measures[j].quota = v ?? 0 })} /></td>
                  <td>{p.measures.length > 1 && <button className="icon" title="Remove measure" onClick={() => set((x) => { x.measures.splice(j, 1) })}>✕</button>}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {p.measures.length < 2 && <button className="btn btn-light" style={{ marginTop: 8 }} onClick={() => set((x) => { x.measures.push({ source: 'Expansion ACV', weight: 0, quota: 0 }) })}>+ Add second measure</button>}
          <p className="note">Quota for meetings is a count; every other measure is in dollars of credit.</p>
        </div>
        <div>
          <h3 className="h3">Payout curve (marginal tiers)</h3>
          <table className="tbl form">
            <thead><tr><th>From attainment</th><th>Rate multiplier</th><th>Payout at band top</th><th /></tr></thead>
            <tbody>
              {p.tiers.map((t, k) => {
                const top = k + 1 < p.tiers.length ? p.tiers[k + 1].from : p.cap ?? 2
                return (
                  <tr key={k}>
                    <td><NumIn value={t.from} f="pct" onChange={(v) => set((x) => { x.tiers[k].from = v ?? 0; x.tiers.sort((a, b) => a.from - b.from) })} /></td>
                    <td><NumIn value={t.mult} f="num2" onChange={(v) => set((x) => { x.tiers[k].mult = v ?? 0 })} /></td>
                    <td className="num">{fmt(payoutAt(top, p), 'pct')} <span className="muted small">at {fmt(top, 'pct')}</span></td>
                    <td>{p.tiers.length > 1 && <button className="icon" title="Remove tier" onClick={() => set((x) => { x.tiers.splice(k, 1) })}>✕</button>}</td>
                  </tr>
                )
              })}
            </tbody>
          </table>
          {p.tiers.length < MAX_TIERS && <button className="btn btn-light" style={{ marginTop: 8 }} onClick={() => set((x) => { const last = x.tiers[x.tiers.length - 1]; x.tiers.push({ from: (last?.from ?? 0) + 0.25, mult: (last?.mult ?? 1) + 0.5 }) })}>+ Add tier</button>}
          <p className="note">Each multiplier applies only to attainment inside its band, like tax brackets. The curve is scaled so 100% attainment pays 100% of target variable.</p>
        </div>
      </div>
      <div style={{ marginTop: 12 }}><button className="link" onClick={() => { if (confirm(`Delete the ${p.name} plan? Reps on it will need a new plan.`)) up((d) => { d.plans.splice(idx, 1) }) }}>Delete this plan</button></div>
    </Card>
  )
}

export function PlansView() {
  const plans = useStore((x) => x.inputs.plans), up = useUpdate()
  const [sel, setSel] = useState(plans[0]?.id ?? '')
  const idx = Math.max(0, plans.findIndex((p) => p.id === sel))
  const p = plans[idx]
  return (
    <Page title="Compensation Plans" sub="OTE, pay mix, measures, payout curve, kickers, payout staging, clawbacks and accounting treatment for each plan." kind="input"
      actions={<button className="btn btn-light" onClick={() => { const id = newId('P'); up((d) => { const c = structuredClone(d.plans[idx]); c.id = id; c.name = `${c.name} (copy)`; d.plans.push(c) }); setSel(id) }}>+ Copy this plan</button>}>
      <div className="toolbar"><Seg value={p?.name ?? ''} options={plans.map((x) => x.name)} onChange={(v) => setSel(plans.find((x) => x.name === v)!.id)} /></div>
      {p && <PlanCard key={p.id} p={p} idx={idx} />}
    </Page>
  )
}

export function RosterView({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const planNames = inp.plans.map((p) => p.id)
  const cols: Col<Rep>[] = [
    { key: 'id', label: 'ID', type: 'text', w: 70 }, { key: 'name', label: 'Name', type: 'text', w: 150 },
    { key: 'planId', label: 'Plan', type: 'select', options: planNames }, { key: 'managerId', label: 'Manager ID', type: 'text', w: 80 },
    { key: 'region', label: 'Region', type: 'select', options: REGIONS }, { key: 'start', label: 'Start', type: 'date' }, { key: 'end', label: 'End', type: 'date' },
    { key: 'rampMonths', label: 'Ramp months', type: 'int' }, { key: 'quota1', label: 'Quota 1 override', type: 'num', nullable: true }, { key: 'quota2', label: 'Quota 2 override', type: 'num', nullable: true },
    { key: 'ote', label: 'OTE override', type: 'num', nullable: true }, { key: 'drawType', label: 'Draw', type: 'select', options: DRAW_TYPES }, { key: 'drawMonthly', label: 'Draw / month', type: 'num' }, { key: 'drawMonths', label: 'Draw months', type: 'int' },
  ]
  return (
    <Page title="Sales Roster" sub="Who is on which plan, their manager (for team credit), start date and ramp, quota overrides and draws." kind="input">
      <Card note={<>Plan IDs: {inp.plans.map((p) => `${p.id} = ${p.name}`).join(' · ')}. Blank overrides use the plan default. Ramp: in month k of tenure, quota is (k+1)/(ramp months+1) of full quota.</>}>
        <EditTable rows={inp.reps} cols={cols}
          onChange={(id, k, v) => up((d) => { const r = d.reps.find((x) => x.id === id)!; (r as unknown as Record<string, unknown>)[k] = v })}
          onDelete={(id) => up((d) => { d.reps = d.reps.filter((x) => x.id !== id) })}
          onAdd={() => up((d) => { d.reps.push({ id: newId('R'), name: 'New rep', planId: d.plans[0]?.id ?? '', managerId: '', region: 'North America', start: d.setup.asOf, end: '', rampMonths: 3, quota1: null, quota2: null, ote: null, drawType: 'None', drawMonthly: 0, drawMonths: 0 }) })}
          extra={[{ label: 'Plan name', render: (r) => <span className="muted small">{inp.plans.find((p) => p.id === r.planId)?.name ?? <span className="bad-text">missing plan</span>}</span> }, { label: 'Target variable', render: (r) => fmt(m.byId.get(r.id)?.tv ?? 0, 'cur') }]} addLabel="+ Add rep" />
      </Card>
    </Page>
  )
}

export function DealsView() {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const [q, setQ] = useState(''), [type, setType] = useState<'All' | Deal['type']>('All')
  const ids = ['', ...inp.reps.map((r) => r.id)]
  const cols: Col<Deal>[] = [
    { key: 'id', label: 'ID', type: 'text', w: 64 }, { key: 'customer', label: 'Customer', type: 'text', cls: 'w-name' }, { key: 'type', label: 'Type', type: 'select', options: DEAL_TYPES },
    { key: 'product', label: 'Product', type: 'select', options: PRODUCTS }, { key: 'close', label: 'Close', type: 'date' }, { key: 'owner', label: 'Owner', type: 'select', options: ids },
    { key: 'splitRep', label: 'Split rep', type: 'select', options: ids }, { key: 'splitPct', label: 'Split %', type: 'pct' }, { key: 'sdr', label: 'SDR', type: 'select', options: ids },
    { key: 'acv', label: 'ACV (yr 1)', type: 'num' }, { key: 'termMonths', label: 'Term (mo)', type: 'int' }, { key: 'rampPct', label: 'Ramp %/yr', type: 'pct' },
    { key: 'prepaid', label: 'Prepaid', type: 'bool' }, { key: 'paidDate', label: 'Invoice paid', type: 'date' }, { key: 'cancelDate', label: 'Cancelled', type: 'date' },
  ]
  const rows = inp.deals.filter((d) => (type === 'All' || d.type === type) && (!q || `${d.customer} ${inp.reps.find((r) => r.id === d.owner)?.name ?? ''}`.toLowerCase().includes(q.toLowerCase())))
  const tot = rows.reduce((s, d) => s + d.acv, 0)
  return (
    <Page title="Deals" sub="Closed-won bookings. Each deal credits its owner, split partner, sourcing SDR and their managers." kind="input">
      <div className="toolbar">
        <Seg value={type} options={['All', ...DEAL_TYPES] as const} onChange={setType} />
        <input className="cell-in text" placeholder="Search customer or rep" value={q} onChange={(e) => setQ(e.target.value)} style={{ width: 240 }} />
        <span className="muted small">{rows.length} deals · {fmt(tot, 'cur')} ACV</span>
      </div>
      <Card note="Rep columns use roster IDs (see the Roster page). Leave Invoice paid blank for unpaid invoices: inside the clawback window they are assumed collected next month; past it, the held commission is forfeited and anything paid is clawed back.">
        <EditTable rows={rows} cols={cols}
          onChange={(id, k, v) => up((d) => { const x = d.deals.find((y) => y.id === id)!; (x as unknown as Record<string, unknown>)[k] = v })}
          onDelete={(id) => up((d) => { d.deals = d.deals.filter((x) => x.id !== id) })}
          onAdd={() => up((d) => { d.deals.push({ id: `D${String(d.deals.length + 1).padStart(3, '0')}`, customer: 'New customer', type: 'New', product: 'Platform', close: d.setup.asOf, owner: d.reps[0]?.id ?? '', splitRep: '', splitPct: 0, sdr: '', acv: 50000, termMonths: 12, rampPct: 0, prepaid: false, paidDate: '', cancelDate: '' }) })}
          addLabel="+ Add deal" />
      </Card>
    </Page>
  )
}

export function SpiffsView() {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const cols: Col<Spiff>[] = [
    { key: 'name', label: 'Name', type: 'text', cls: 'w-name' }, { key: 'from', label: 'From', type: 'date' }, { key: 'to', label: 'To', type: 'date' },
    { key: 'dealType', label: 'Deal type', type: 'select', options: ['Any', ...DEAL_TYPES] }, { key: 'product', label: 'Product', type: 'select', options: ['Any', ...PRODUCTS] },
    { key: 'minAcv', label: 'Min ACV', type: 'num' }, { key: 'minTermMonths', label: 'Min term (mo)', type: 'int' }, { key: 'amount', label: 'Fixed $', type: 'num' }, { key: 'pctAcv', label: '% of ACV', type: 'pct' },
  ]
  return (
    <Page title="SPIFFs" sub="Short, time-boxed bonuses that steer behaviour without changing the core plan." kind="input">
      <Card note="A deal qualifies when it closes inside the window and meets every filter. The SPIFF is paid to the owner and split partner by their share in the close month, outside quota, and is capitalized with the deal's commission.">
        <EditTable rows={inp.spiffs} cols={cols}
          onChange={(id, k, v) => up((d) => { const x = d.spiffs.find((y) => y.id === id)!; (x as unknown as Record<string, unknown>)[k] = v })}
          onDelete={(id) => up((d) => { d.spiffs = d.spiffs.filter((x) => x.id !== id) })}
          onAdd={() => up((d) => { d.spiffs.push({ id: newId('S'), name: 'New SPIFF', from: d.setup.asOf, to: d.setup.asOf, dealType: 'New', product: 'Any', minAcv: 0, minTermMonths: 0, amount: 1000, pctAcv: 0 }) })} addLabel="+ Add SPIFF" />
      </Card>
    </Page>
  )
}

export function ActivityView() {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const sdrs = inp.reps.filter((r) => inp.plans.find((p) => p.id === r.planId)?.measures.some((x) => x.source === 'Meetings'))
  return (
    <Page title="SDR Activity" sub="Qualified meetings held each month, for plans that pay on meetings." kind="input">
      <Card>
        <div className="scroll"><table className="tbl wide form">
          <thead><tr><th className="sticky">Rep</th>{Array.from({ length: N_MONTHS }, (_, i) => <th key={i}>{monthLabel(i, inp.setup.firstFY)}</th>)}</tr></thead>
          <tbody>{sdrs.map((r) => <tr key={r.id}><td className="sticky">{r.name}</td>{Array.from({ length: N_MONTHS }, (_, i) => <td key={i}><NumIn width={64} value={inp.meetings[r.id]?.[i] ?? 0} f="int" onChange={(v) => up((d) => { const a = (d.meetings[r.id] ??= Array(N_MONTHS).fill(0)); a[i] = Math.max(0, Math.round(v ?? 0)) })} /></td>)}</tr>)}</tbody>
        </table></div>
        {!sdrs.length && <p className="note">No plan pays on meetings. Add a "Meetings" measure to a plan to use this page.</p>}
      </Card>
    </Page>
  )
}

export function DisputesView({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const ids = inp.reps.map((r) => r.id), dealIds = ['', ...inp.deals.map((d) => d.id)]
  const cols: Col<Dispute>[] = [
    { key: 'repId', label: 'Rep', type: 'select', options: ids }, { key: 'dealId', label: 'Deal', type: 'select', options: dealIds }, { key: 'raised', label: 'Raised', type: 'date' },
    { key: 'reason', label: 'Reason', type: 'text', cls: 'w-name' }, { key: 'amount', label: 'Amount', type: 'num' }, { key: 'status', label: 'Status', type: 'select', options: DISPUTE_STATUS },
    { key: 'resolved', label: 'Resolved', type: 'date' }, { key: 'resolution', label: 'Resolution note', type: 'text', cls: 'w-name' },
  ]
  const open = inp.disputes.filter((d) => d.status === 'Open')
  const overdue = open.filter((d) => (Date.parse(inp.setup.asOf) - Date.parse(d.raised)) / 864e5 > inp.setup.disputeDays)
  const days = inp.disputes.filter((d) => d.resolved).map((d) => (Date.parse(d.resolved) - Date.parse(d.raised)) / 864e5)
  return (
    <Page title="Dispute Log" sub="Every statement question, its outcome and who decided. Approved disputes are paid as an adjustment in the month resolved." kind="input">
      <div className="kpis">
        <div className="kpi"><div className="kpi-label">Open</div><div className="kpi-value">{open.length}</div><div className={`kpi-sub ${overdue.length ? 'bad' : 'good'}`}>{overdue.length ? `${overdue.length} past the ${inp.setup.disputeDays}-day window` : 'All inside the window'}</div></div>
        <div className="kpi"><div className="kpi-label">Approved</div><div className="kpi-value">{inp.disputes.filter((d) => d.status === 'Approved').length}</div><div className="kpi-sub">{fmt(inp.disputes.filter((d) => d.status === 'Approved').reduce((s, d) => s + d.amount, 0), 'cur')} paid</div></div>
        <div className="kpi"><div className="kpi-label">Rejected</div><div className="kpi-value">{inp.disputes.filter((d) => d.status === 'Rejected').length}</div><div className="kpi-sub">Kept as the audit trail</div></div>
        <div className="kpi"><div className="kpi-label">Average days to resolve</div><div className="kpi-value">{days.length ? (days.reduce((s, x) => s + x, 0) / days.length).toFixed(0) : '–'}</div><div className="kpi-sub">Raised to resolved</div></div>
      </div>
      <Card>
        <EditTable rows={inp.disputes} cols={cols} rowClass={(d) => (overdue.includes(d) ? 'row-bad' : '')}
          onChange={(id, k, v) => up((d) => { const x = d.disputes.find((y) => y.id === id)!; (x as unknown as Record<string, unknown>)[k] = v })}
          onDelete={(id) => up((d) => { d.disputes = d.disputes.filter((x) => x.id !== id) })}
          onAdd={() => up((d) => { d.disputes.push({ id: newId('Q'), repId: d.reps[0]?.id ?? '', dealId: '', raised: d.setup.asOf, reason: '', amount: 0, status: 'Open', resolved: '', resolution: '' }) })} addLabel="+ Log a dispute"
          extra={[{ label: 'Rep name', render: (d) => m.byId.get(d.repId)?.rep.name ?? '' }]} />
      </Card>
    </Page>
  )
}
