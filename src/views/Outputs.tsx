// Output pages: dashboard, rep statement, payout schedule, commission expense (ASC 340-40), checks.
import { useMemo, useState } from 'react'
import { Bar, BarChart, CartesianGrid, Cell, ComposedChart, Legend, Line, LineChart, ReferenceDot, ReferenceLine, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts'
import { Seg } from '../components'
import { fmt, money } from '../format'
import { idxOf, monthLabel, NEVER } from '../model/dates'
import { companyKpis, fySum, payoutAt, SLOT_NAMES, type Line as LLine, type Model } from '../model/engine'
import type { Inputs } from '../model/types'
import { useStore, useUpdate } from '../store'
import { Badge, Card, Kpi, NumIn, Page, SelectIn, TextIn } from '../ui'

export const C = { navy: '#0B2545', gold: '#A8854A', blue: '#1F4E79', grey: '#94A3B8', green: '#1E6B3A', red: '#9B1C1C', soft: '#C9D1DD' }
const axis = { fontSize: 12, fill: '#5B6B82' }
const tip = { contentStyle: { fontSize: 12, borderRadius: 4, border: '1px solid #DCE1E8' } }

export function Dashboard({ m, go }: { m: Model; go: (t: string) => void }) {
  const inp = useStore((x) => x.inputs)
  const k = useMemo(() => companyKpis(inp, m), [inp, m])
  const fy = inp.setup.firstFY
  const reps = k.k.filter((x) => x.quota > 0 && x.r.plan.role !== 'Manager').sort((a, b) => b.att - a.att)
  const attData = reps.map((x) => ({ name: x.r.rep.name, att: Math.round(x.att * 1000) / 10, role: x.r.plan.role }))
  const months = Array.from({ length: m.N }, (_, i) => ({ m: monthLabel(i, fy), Expense: Math.round(m.co.expense[i]), Cash: Math.round(m.co.cash[i]), Deferred: Math.round(m.co.assetClose[i]) }))
  const openDisputes = inp.disputes.filter((d) => d.status === 'Open').length
  return (
    <Page title="Dashboard" sub={`Fiscal ${fy}: attainment, payout against target, cost of sales and how commission expense differs from cash under ASC 340-40.`} kind="output">
      <div className="kpis">
        <Kpi label="Variable comp earned" value={money(k.variable)} sub={`${fmt(k.payoutPct, 'pct')} of ${money(k.target)} target`} tone={k.payoutPct > 1.15 ? 'bad' : undefined} />
        <Kpi label="Reps at or above quota" value={fmt(k.atQuota, 'pct')} sub={`${Math.round(k.atQuota * k.quotaReps)} of ${k.quotaReps} quota carriers`} tone={k.atQuota >= 0.6 ? 'good' : 'bad'} />
        <Kpi label="Cost of sales" value={fmt(k.costOfSales, 'pct')} sub={`Sales pay / ${money(k.newAcv)} new ACV`} />
        <Kpi label="AE effective rate" value={fmt(k.aeEffRate, 'pct')} sub={`AE quota to OTE ${fmt(k.quotaToOte, 'mult')}`} />
        <Kpi label="Commission expense (P&L)" value={money(k.expense)} sub="After capitalization" />
        <Kpi label="Commissions paid (cash)" value={money(k.cash)} sub={`Lag ${inp.setup.payLag} month${inp.setup.payLag === 1 ? '' : 's'} after statement`} />
        <Kpi label="Deferred commissions" value={money(k.asset)} sub={`Year end, amortized over ${inp.setup.amortMonths} months`} />
        <Kpi label="Clawbacks and forfeits" value={money(k.clawbacks)} sub={openDisputes ? `${openDisputes} open dispute${openDisputes > 1 ? 's' : ''}` : 'No open disputes'} tone={openDisputes ? 'bad' : undefined} />
      </div>
      <div className="chart-grid">
        <Card title="Attainment by rep" note="Quota-carrying reps on their first measure. The dashed line is 100% of quota.">
          <ResponsiveContainer width="100%" height={Math.max(240, attData.length * 26 + 40)}>
            <BarChart data={attData} layout="vertical" margin={{ left: 10, right: 30 }}>
              <CartesianGrid horizontal={false} stroke="#E6EAF0" />
              <XAxis type="number" tick={axis} tickFormatter={(v) => `${v}%`} domain={[0, (max: number) => Math.max(150, Math.ceil(max / 25) * 25)]} />
              <YAxis type="category" dataKey="name" tick={axis} width={100} />
              <Tooltip {...tip} formatter={(v) => [`${v}%`, 'Attainment']} />
              <ReferenceLine x={100} stroke={C.navy} strokeDasharray="4 3" />
              <Bar dataKey="att" radius={[0, 3, 3, 0]} barSize={16}>{attData.map((d) => <Cell key={d.name} fill={d.att >= 100 ? C.gold : C.blue} />)}</Bar>
            </BarChart>
          </ResponsiveContainer>
        </Card>
        <Card title="Attainment distribution" note="A healthy plan puts most reps between 50% and 150%. A long tail at the bottom or a few reps far above points to quota or territory problems.">
          <ResponsiveContainer width="100%" height={260}>
            <BarChart data={k.bands} margin={{ top: 16 }}>
              <CartesianGrid vertical={false} stroke="#E6EAF0" />
              <XAxis dataKey="label" tick={axis} />
              <YAxis allowDecimals={false} tick={axis} />
              <Tooltip {...tip} formatter={(v) => [v, 'Reps']} />
              <Bar dataKey="n" fill={C.navy} radius={[3, 3, 0, 0]} barSize={48} label={{ position: 'top', fontSize: 12, fill: C.navy }} />
            </BarChart>
          </ResponsiveContainer>
        </Card>
      </div>
      <Card title="Commission expense vs cash paid" note="Cash follows statements. Expense is smaller early on because capitalized commissions are spread over the amortization period; the gap builds the deferred commission asset.">
        <ResponsiveContainer width="100%" height={280}>
          <ComposedChart data={months} margin={{ right: 10 }}>
            <CartesianGrid vertical={false} stroke="#E6EAF0" />
            <XAxis dataKey="m" tick={axis} interval={1} />
            <YAxis tick={axis} tickFormatter={(v) => money(v)} />
            <Tooltip {...tip} formatter={(v) => money(Number(v))} />
            <Legend wrapperStyle={{ fontSize: 12 }} />
            <Bar dataKey="Cash" fill={C.soft} barSize={18} />
            <Line dataKey="Expense" stroke={C.gold} strokeWidth={2.5} dot={false} />
          </ComposedChart>
        </ResponsiveContainer>
      </Card>
      <Card title="Results by rep">
        <div className="scroll"><table className="tbl wide">
          <thead><tr><th>Rep</th><th style={{ textAlign: 'left' }}>Plan</th><th>Quota</th><th>Credit</th><th>Attainment</th><th>Target variable</th><th>Earned</th><th>% of target</th><th>Paid in cash</th><th /></tr></thead>
          <tbody>{k.k.map((x) => (
            <tr key={x.r.rep.id}>
              <td>{x.r.rep.name}</td><td>{x.r.plan.name}</td>
              <td className="num">{fmt(x.quota, x.r.measures[0]?.source === 'Meetings' ? 'int' : 'cur')}</td><td className="num">{fmt(x.credit, x.r.measures[0]?.source === 'Meetings' ? 'int' : 'cur')}</td>
              <td className={`num ${x.att >= 1 ? 'ok-text' : x.att < 0.5 ? 'bad-text' : ''}`}>{fmt(x.att, 'pct')}</td>
              <td className="num">{fmt(x.target, 'cur')}</td><td className="num">{fmt(x.earned, 'cur')}</td><td className="num">{fmt(x.pctTarget, 'pct')}</td><td className="num">{fmt(x.paid, 'cur')}</td>
              <td><button className="link" onClick={() => { sessionStorage.setItem('rep', x.r.rep.id); go('statement') }}>Statement</button></td>
            </tr>))}
          </tbody>
        </table></div>
      </Card>
    </Page>
  )
}

export function lineStatus(l: LLine, asOfIdx: number): [string, 'ok' | 'bad' | 'info'] {
  if (l.clawback > 0) return ['Clawed back', 'bad']
  if (l.failIdx !== NEVER && l.forfeit > 0) return ['Hold forfeited', 'bad']
  if (l.woIdx !== NEVER) return ['Contract ended', 'info']
  if (l.idx > asOfIdx) return ['Future credit', 'info']
  if (l.hold > 0 && l.releaseIdx > asOfIdx) return ['Part held', 'info']
  return ['Paid', 'ok']
}

function PayoutCurve({ plan, att }: { plan: Model['reps'][number]['plan']; att: number }) {
  const top = Math.max(2, Math.ceil((att + 0.25) * 4) / 4)
  const data = Array.from({ length: Math.round(top * 20) + 1 }, (_, i) => { const a = i / 20; return { a: Math.round(a * 100), p: Math.round(payoutAt(a, plan) * 1000) / 10 } })
  const cur = { a: Math.round(att * 100), p: Math.round(payoutAt(att, plan) * 1000) / 10 }
  return (
    <ResponsiveContainer width="100%" height={250}>
      <LineChart data={data} margin={{ top: 10, right: 20 }}>
        <CartesianGrid stroke="#E6EAF0" />
        <XAxis dataKey="a" type="number" domain={[0, top * 100]} ticks={Array.from({ length: Math.round(top * 2) + 1 }, (_, i) => i * 50)} tick={axis} tickFormatter={(v) => `${v}%`} label={{ value: 'Attainment', position: 'insideBottom', offset: -2, fontSize: 11, fill: '#5B6B82' }} height={36} />
        <YAxis tick={axis} tickFormatter={(v) => `${v}%`} />
        <Tooltip {...tip} formatter={(v) => [`${v}%`, 'Payout % of target']} labelFormatter={(l) => `Attainment ${l}%`} />
        <ReferenceLine x={100} stroke={C.grey} strokeDasharray="4 3" />
        <Line dataKey="p" stroke={C.navy} strokeWidth={2.5} dot={false} />
        <ReferenceDot x={cur.a} y={cur.p} r={6} fill={C.gold} stroke="#fff" label={{ value: `${cur.a}% → ${cur.p}%`, position: 'top', fontSize: 12, fill: C.navy }} />
      </LineChart>
    </ResponsiveContainer>
  )
}

export function RepStatement({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const [repId, setRepId] = useState(() => sessionStorage.getItem('rep') ?? inp.reps[0]?.id ?? '')
  const rc = m.byId.get(repId) ?? m.reps[0]
  const [form, setForm] = useState({ dealId: '', reason: '', amount: 0 })
  if (!rc) return null
  const fy = inp.setup.firstFY, asOf = idxOf(inp.setup.asOf, fy)
  const name = (id: string) => inp.reps.find((r) => r.id === id)?.name ?? ''
  const mgr = name(rc.rep.managerId)
  const m1 = rc.measures[0]
  const att = m1 ? m1.att[Math.min(11, asOf)] : 0
  const earned = fySum(rc.gross, 0), target = rc.measures.reduce((s, x) => s + x.tpFY[11], 0)
  const lines = m.lines.filter((l) => l.rep === rc.rep.id && (l.credit || l.extras)).sort((a, b) => a.idx - b.idx)
  const disputes = inp.disputes.filter((d) => d.repId === rc.rep.id)
  const p = rc.plan
  const months = Array.from({ length: m.N }, (_, i) => i).filter((i) => rc.gross[i] || rc.statement[i] || rc.cash[i] || rc.clawbacks[i])
  return (
    <Page title="Rep Statement" sub="What a rep sees: their plan on one page, where they stand on the payout curve, every credited deal and every payment." kind="output"
      actions={<label className="picker">Rep <select className="cell-in select" value={rc.rep.id} onChange={(e) => { setRepId(e.target.value); sessionStorage.setItem('rep', e.target.value) }}>{inp.reps.map((r) => <option key={r.id} value={r.id}>{r.name}</option>)}</select></label>}>
      <div className="kpis">
        <Kpi label={`Attainment (${m1?.source ?? ''})`} value={fmt(att, 'pct')} sub={`${fmt(m1?.cum[Math.min(11, asOf)] ?? 0, m1?.source === 'Meetings' ? 'int' : 'cur')} of ${fmt(m1?.qFY[11] ?? 0, m1?.source === 'Meetings' ? 'int' : 'cur')} quota`} tone={att >= 1 ? 'good' : undefined} />
        <Kpi label="Earned this fiscal year" value={money(earned)} sub={`${fmt(target ? earned / target : 0, 'pct')} of ${money(target)} target`} />
        <Kpi label="Paid to date" value={money(rc.cash.slice(0, asOf + 1).reduce((s, v) => s + v, 0))} sub={`Through ${monthLabel(asOf, fy)}`} />
        <Kpi label="Owed by rep" value={money(rc.cbBal[asOf] + rc.dbBal[asOf])} sub={rc.cbBal[asOf] + rc.dbBal[asOf] > 0 ? 'Clawbacks or draws to recover' : 'Nothing outstanding'} />
      </div>
      <div className="chart-grid">
        <Card title="Plan summary">
          <table className="tbl"><tbody>
            <tr><td>Plan</td><td>{p.name} ({p.role}){mgr ? ` · reports to ${mgr}` : ''}</td></tr>
            <tr><td>OTE and pay mix</td><td>{fmt(rc.ote, 'cur')} · {Math.round((1 - p.variablePct) * 100)}:{Math.round(p.variablePct * 100)} base:variable · target variable {fmt(rc.tv, 'cur')}</td></tr>
            {rc.measures.map((x, j) => <tr key={j}><td>Measure {j + 1}</td><td>{x.source} · weight {fmt(x.weight, 'pct')} · annual quota {fmt(x.quota, x.source === 'Meetings' ? 'int' : 'cur')}{x.source !== 'Meetings' && x.rate ? ` · base rate ${fmt(x.rate, 'pct')}` : ''}</td></tr>)}
            <tr><td>Accelerators</td><td>{p.tiers.map((t, i) => `${Math.round(t.from * 100)}%${i + 1 < p.tiers.length ? ` to ${Math.round(p.tiers[i + 1].from * 100)}%` : ' and up'}: ${t.mult}x`).join(' · ')}{p.cap ? ` · capped at ${fmt(p.cap, 'pct')}` : ' · uncapped'}</td></tr>
            <tr><td>Deals</td><td>Credited on {p.creditBasis}{p.multiYearKicker ? ` · +${fmt(p.multiYearKicker, 'pct')} of ACV per extra year` : ''}{p.prepayKicker ? ` · +${fmt(p.prepayKicker, 'pct')} if prepaid` : ''}</td></tr>
            <tr><td>Payment</td><td>{p.payFreq}, paid {inp.setup.payLag} month after the statement · {fmt(p.paidAtSigning, 'pct')} at signing, rest when the invoice is paid</td></tr>
            <tr><td>Clawback</td><td>{p.clawbackMethod} within {p.clawbackMonths} months if the customer cancels or never pays</td></tr>
            {rc.rep.drawType !== 'None' && <tr><td>Draw</td><td>{rc.rep.drawType} {fmt(rc.rep.drawMonthly, 'cur')} a month for {rc.rep.drawMonths} months</td></tr>}
          </tbody></table>
        </Card>
        <Card title="Where you are on the payout curve" note="Payout as a share of target variable at each attainment level. The gold dot is year-to-date attainment.">
          <PayoutCurve plan={p} att={att} />
        </Card>
      </div>
      <Card title="Credited deals" note="Base commission = credit × base rate + kickers and SPIFFs; accelerators above quota are paid on the month's total, not deal by deal.">
        <div className="scroll tall"><table className="tbl wide">
          <thead><tr><th>Deal</th><th style={{ textAlign: 'left' }}>Customer</th><th style={{ textAlign: 'left' }}>Credit line</th><th>Credit month</th><th>Credit</th><th>Kicker + SPIFF</th><th>Base commission</th><th>Held</th><th>Clawback</th><th style={{ textAlign: 'left' }}>Status</th></tr></thead>
          <tbody>{lines.map((l, i) => { const [s, tone] = lineStatus(l, asOf); return (
            <tr key={i}><td>{l.deal.id}</td><td>{l.deal.customer} <span className="muted small">{l.deal.type}{l.share < 1 ? ` · ${fmt(l.share, 'pct')} share` : ''}</span></td><td>{SLOT_NAMES[l.slot]}</td><td className="num">{monthLabel(l.idx, fy)}</td>
              <td className="num">{fmt(l.credit, 'cur')}</td><td className="num">{fmt(l.extras, 'cur')}</td><td className="num">{fmt(l.base, 'cur')}</td><td className="num">{fmt(l.hold, 'cur')}</td><td className="num">{fmt(l.clawback, 'cur')}</td><td><Badge ok={tone === 'info' ? 'info' : tone === 'ok'}>{s}</Badge></td></tr>) })}
          </tbody>
        </table></div>
        {rc.measures.some((x) => x.source === 'Meetings') && <p className="note">Meetings credit comes from the SDR Activity page.</p>}
      </Card>
      <Card title="Statements and payments">
        <div className="scroll"><table className="tbl wide">
          <thead><tr><th>Month</th><th>Earned</th><th>Held</th><th>Released</th><th>Clawbacks recovered</th><th>Draw top-up</th><th>Draw recovered</th><th>Net statement</th><th>Paid</th></tr></thead>
          <tbody>{months.map((i) => (
            <tr key={i} className={i <= asOf ? '' : 'muted'}><td>{monthLabel(i, fy)}{i > asOf ? ' (forecast)' : ''}</td><td className="num">{fmt(rc.gross[i], 'cur')}</td><td className="num">{fmt(-rc.holds[i], 'cur')}</td><td className="num">{fmt(rc.releases[i], 'cur')}</td>
              <td className="num">{fmt(-rc.recCb[i], 'cur')}</td><td className="num">{fmt(rc.topUp[i], 'cur')}</td><td className="num">{fmt(-rc.recDraw[i], 'cur')}</td><td className="num"><b>{fmt(rc.statement[i], 'cur')}</b></td><td className="num">{fmt(rc.cash[i], 'cur')}</td></tr>))}
          </tbody>
        </table></div>
      </Card>
      <Card title="Disputes" note={`Disputes should be raised within ${inp.setup.disputeDays} days of the statement. Approved amounts are paid in the month resolved.`}>
        {disputes.length > 0 && <table className="tbl"><thead><tr><th style={{ textAlign: 'left' }}>Raised</th><th style={{ textAlign: 'left' }}>Deal</th><th style={{ textAlign: 'left' }}>Reason</th><th>Amount</th><th style={{ textAlign: 'left' }}>Status</th><th style={{ textAlign: 'left' }}>Resolution</th></tr></thead>
          <tbody>{disputes.map((d) => <tr key={d.id}><td>{d.raised}</td><td>{d.dealId}</td><td>{d.reason}</td><td className="num">{fmt(d.amount, 'cur')}</td><td><Badge ok={d.status === 'Open' ? 'info' : d.status === 'Approved'}>{d.status}</Badge></td><td className="small">{d.resolution}</td></tr>)}</tbody></table>}
        <div className="form-grid" style={{ marginTop: 14 }}>
          <label>Deal<SelectIn value={form.dealId} options={['', ...lines.map((l) => l.deal.id).filter((v, i, a) => a.indexOf(v) === i)]} onChange={(v) => setForm({ ...form, dealId: v })} /></label>
          <label>Reason<TextIn value={form.reason} onChange={(v) => setForm({ ...form, reason: v })} /></label>
          <label>Amount claimed<NumIn value={form.amount} f="cur" onChange={(v) => setForm({ ...form, amount: v ?? 0 })} /></label>
          <label>&nbsp;<button className="btn btn-primary" disabled={!form.reason} onClick={() => { up((d) => { d.disputes.push({ id: `Q${d.disputes.length + 1}${Date.now().toString(36).slice(-3)}`, repId: rc.rep.id, dealId: form.dealId, raised: d.setup.asOf, reason: form.reason, amount: form.amount, status: 'Open', resolved: '', resolution: '' }) }); setForm({ dealId: '', reason: '', amount: 0 }) }}>Raise dispute</button></label>
        </div>
      </Card>
    </Page>
  )
}

export function PayoutSchedule({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs)
  const [view, setView] = useState<'Paid (cash)' | 'Net statement' | 'Earned'>('Paid (cash)')
  const fy = inp.setup.firstFY, asOf = idxOf(inp.setup.asOf, fy)
  const arr = (r: Model['reps'][number]) => (view === 'Earned' ? r.gross : view === 'Net statement' ? r.statement : r.cash)
  const tot = Array.from({ length: m.N }, (_, i) => m.reps.reduce((s, r) => s + arr(r)[i], 0))
  return (
    <Page title="Payout Schedule" sub="Every rep, every month: commission earned, net statements, and cash through payroll." kind="output" actions={<Seg value={view} options={['Paid (cash)', 'Net statement', 'Earned'] as const} onChange={setView} />}>
      <Card>
        <div className="scroll tall"><table className="tbl wide monthly">
          <thead><tr><th className="sticky">Rep</th>{Array.from({ length: m.N }, (_, i) => <th key={i} className={i <= asOf ? 'act' : ''}>{monthLabel(i, fy)}<br /><span className="small">{i <= asOf ? 'Actual' : 'Forecast'}</span></th>)}<th>FY {fy}</th><th>FY {fy + 1}</th></tr></thead>
          <tbody>
            {m.reps.map((r) => <tr key={r.rep.id}><td className="sticky">{r.rep.name} <span className="muted small">{r.plan.role}</span></td>{arr(r).map((v, i) => <td key={i} className={`num ${i <= asOf ? 'act' : ''}`}>{fmt(v, 'num')}</td>)}<td className="num out">{fmt(fySum(arr(r), 0), 'num')}</td><td className="num out">{fmt(fySum(arr(r), 1), 'num')}</td></tr>)}
            <tr className="tot"><td className="sticky">Total</td>{tot.map((v, i) => <td key={i} className="num">{fmt(v, 'num')}</td>)}<td className="num">{fmt(fySum(tot, 0), 'num')}</td><td className="num">{fmt(fySum(tot, 1), 'num')}</td></tr>
          </tbody>
        </table></div>
      </Card>
    </Page>
  )
}

export function AscView({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs)
  const fy = inp.setup.firstFY, asOf = idxOf(inp.setup.asOf, fy), co = m.co, t = inp.setup.payrollTaxPct
  const rows: [string, number[], ('tot' | 'key' | 'sec' | 'muted')?][] = [
    ['Commission cost', [], 'sec'],
    ['Gross commissions earned', co.gross], ['Incl. employer taxes', co.gross.map((v) => v * (1 + t))], ['Capitalized: new and expansion', co.capA], ['Capitalized: renewals', co.capB], ['Expensed as incurred', co.expensed, 'tot'],
    ['Commission expense (P&L)', [], 'sec'],
    ['Expensed as incurred', co.expensed], ['Amortization of deferred commissions', co.amort], ['Write-offs: contracts cancelled or never paid', co.writeoffs], ['Draw guarantees (non-recoverable)', co.topUpNR], ['Less: clawbacks', co.clawbacks.map((v) => -v)], ['Less: forfeited holds', co.forfeits.map((v) => -v)], ['Commission expense', co.expense, 'key'],
    ['Deferred commissions (balance sheet)', [], 'sec'],
    ['Opening', co.assetOpen], ['Add: capitalized', co.capA.map((v, i) => v + co.capB[i])], ['Less: amortization', co.amort.map((v) => -v)], ['Less: write-offs', co.writeoffs.map((v) => -v)], ['Closing deferred commissions', co.assetClose, 'key'],
    ['Cash and accruals (before employer taxes)', [], 'sec'],
    ['Commissions paid (cash)', co.cash], ['Accrued commissions payable', co.accrued, 'tot'], ['Of which held until invoices are paid', co.holdsOut, 'muted'],
  ]
  return (
    <Page title="Commission Expense & ASC 340-40" sub="Commissions that win a contract are capitalized and amortized, so P&L expense differs from cash paid. This is the schedule your controller needs for the close." kind="output">
      <div className="alert-row">
        <div className="alert"><b>{money(fySum(co.capA, 0) + fySum(co.capB, 0))}</b> capitalized in FY {fy}, amortized over {inp.setup.amortMonths} months (new and expansion){inp.setup.renewalAmortMonths <= 12 ? '; renewal commissions expensed under the practical expedient' : `, ${inp.setup.renewalAmortMonths} months for renewals`}.</div>
        <div className="alert"><b>{money(fySum(co.expense, 0))}</b> commission expense vs <b>{money(fySum(co.cash, 0))}</b> paid in FY {fy}. Deferred commissions at year end: <b>{money(co.assetClose[11])}</b>.</div>
        <div className={`alert ${m.checks[0].ok ? 'ok' : 'bad'}`}>Accrued commissions tie out to holds, carried amounts and unpaid statements every month: <b>{m.checks[0].ok ? 'yes' : 'no'}</b>.</div>
      </div>
      <Card>
        <div className="scroll tall"><table className="tbl wide monthly">
          <thead><tr><th className="sticky">Line</th>{Array.from({ length: m.N }, (_, i) => <th key={i} className={i <= asOf ? 'act' : ''}>{monthLabel(i, fy)}</th>)}<th>FY {fy}</th><th>FY {fy + 1}</th></tr></thead>
          <tbody>{rows.map(([label, v, st], k) => st === 'sec'
            ? <tr key={k} className="sec"><td className="sticky">{label}</td>{Array.from({ length: m.N + 2 }, (_, i) => <td key={i} />)}</tr>
            : <tr key={k} className={st === 'key' ? 'out-row tot' : st === 'tot' ? 'tot' : ''}><td className={`sticky ind1 ${st === 'muted' ? 'muted small' : ''}`}>{label}</td>{v.map((x, i) => <td key={i} className={`num ${i <= asOf ? 'act' : ''}`}>{fmt(x, 'num')}</td>)}
              {label.startsWith('Closing') || label.startsWith('Opening') || label.startsWith('Accrued') || label.startsWith('Of which') ? <><td className="num">{fmt(v[11], 'num')}</td><td className="num">{fmt(v[23], 'num')}</td></> : <><td className="num">{fmt(fySum(v, 0), 'num')}</td><td className="num">{fmt(fySum(v, 1), 'num')}</td></>}</tr>)}
          </tbody>
        </table></div>
        <p className="note">Write-offs remove the unamortized balance of a deal's base commission when the customer cancels or never pays; amortization on that deal stops from the next month. Employer payroll taxes are capitalized with the commission. Cash and accruals exclude employer taxes, which are paid through payroll.</p>
      </Card>
    </Page>
  )
}

export function ChecksView({ m }: { m: Model }) {
  return (
    <Page title="Checks" sub="Integrity checks. The Excel download carries the same checks as live formulas." kind="check">
      <Card>
        <table className="tbl"><thead><tr><th style={{ textAlign: 'left' }}>Check</th><th style={{ textAlign: 'left' }}>Status</th><th style={{ textAlign: 'left' }}>Detail</th></tr></thead>
          <tbody>{m.checks.map((c) => <tr key={c.name}><td>{c.name}</td><td><Badge ok={c.ok}>{c.ok ? 'OK' : 'Review'}</Badge></td><td className="small">{c.detail}</td></tr>)}</tbody></table>
      </Card>
    </Page>
  )
}

export type { Inputs }
