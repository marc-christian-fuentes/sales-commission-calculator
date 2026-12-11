// Tools: what-if estimator, plan design scenarios, SaaS operating model link.
import { useMemo, useRef, useState } from 'react'
import { Bar, BarChart, CartesianGrid, Legend, Line, LineChart, ReferenceLine, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts'
import { saveAs } from 'file-saver'
import { fmt, money } from '../format'
import { idxOf, monthLabel } from '../model/dates'
import { fySum, payoutAt, runModel, runScenarios, type Model } from '../model/engine'
import { bookingsTemplate, commissionSchedule, importBookings, renumber, type ImportResult } from '../model/link'
import { DEAL_TYPES, MAX_TIERS, PRODUCTS, type Deal } from '../model/types'
import { useStore, useUpdate } from '../store'
import { Badge, Card, DateIn, Kpi, NumIn, Page, SelectIn } from '../ui'
import { C } from './Outputs'

const axis = { fontSize: 12, fill: '#5B6B82' }

export function Estimator({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs)
  const sellers = inp.reps.filter((r) => m.byId.get(r.id)?.measures.some((x) => x.source !== 'Meetings'))
  const [d, setD] = useState<Deal>(() => ({ id: 'WHATIF', customer: 'What-if deal', type: 'New', product: 'Platform', close: inp.setup.asOf, owner: sellers[0]?.id ?? '', splitRep: '', splitPct: 0, sdr: '', acv: 120000, termMonths: 36, rampPct: 0, prepaid: false, paidDate: '', cancelDate: '' }))
  const after = useMemo(() => { const alt = structuredClone(inp); alt.deals.push(d); return runModel(alt) }, [inp, d])
  const fy = Math.max(0, Math.floor(idxOf(d.close, inp.setup.firstFY) / 12))
  const b = m.byId.get(d.owner), a = after.byId.get(d.owner)
  if (!b || !a) return <Page title="What-if Estimator" sub="Pick a rep on a selling plan." kind="calc"><span /></Page>
  const e0 = fySum(b.gross, fy), e1 = fySum(a.gross, fy)
  const yEnd = Math.min(m.N - 1, fy * 12 + 11)
  const att0 = b.measures[0]?.att[yEnd] ?? 0, att1 = a.measures[0]?.att[yEnd] ?? 0
  const mgrB = m.byId.get(b.rep.managerId), mgrA = after.byId.get(b.rep.managerId)
  const set = (p: Partial<Deal>) => setD({ ...d, ...p })
  return (
    <Page title="What-if Estimator" sub="Type in a deal and see what it pays before it closes: extra commission, new attainment and where it lands on the curve." kind="calc">
      <Card title="The deal">
        <div className="form-grid">
          <label>Rep<select className="cell-in select input" value={d.owner} onChange={(e) => set({ owner: e.target.value })}>{sellers.map((r) => <option key={r.id} value={r.id}>{r.name}</option>)}</select><span className="muted small">{b.rep.name} · {b.plan.name}</span></label>
          <label>Deal type<SelectIn value={d.type} options={DEAL_TYPES} onChange={(v) => set({ type: v as Deal['type'] })} /></label>
          <label>Product<SelectIn value={d.product} options={PRODUCTS} onChange={(v) => set({ product: v })} /></label>
          <label>Close date<DateIn value={d.close} onChange={(v) => set({ close: v })} /></label>
          <label>ACV (year 1)<NumIn value={d.acv} f="cur" onChange={(v) => set({ acv: v ?? 0 })} /></label>
          <label>Term (months)<NumIn value={d.termMonths} f="int" onChange={(v) => set({ termMonths: Math.max(1, Math.min(60, Math.round(v ?? 12))) })} /></label>
          <label>Ramp (ACV increase per year)<NumIn value={d.rampPct} f="pct" onChange={(v) => set({ rampPct: v ?? 0 })} /></label>
          <label className="chk" style={{ flexDirection: 'row', alignItems: 'center', marginTop: 18 }}><input type="checkbox" checked={d.prepaid} onChange={(e) => set({ prepaid: e.target.checked })} />Customer prepays</label>
        </div>
      </Card>
      <div className="kpis">
        <Kpi label="Extra commission this fiscal year" value={money(e1 - e0)} sub={`${fmt(d.acv ? (e1 - e0) / d.acv : 0, 'pct')} of the deal's ACV`} tone="good" />
        <Kpi label="Attainment at year end" value={fmt(att1, 'pct')} sub={`from ${fmt(att0, 'pct')}`} />
        <Kpi label="Payout % of target" value={fmt(payoutAt(att1, b.plan), 'pct')} sub={`from ${fmt(payoutAt(att0, b.plan), 'pct')}`} />
        <Kpi label="Manager's extra commission" value={mgrB && mgrA ? money(fySum(mgrA.gross, fy) - fySum(mgrB.gross, fy)) : '–'} sub={mgrB ? mgrB.rep.name : 'No manager on roster'} />
      </div>
      <Card title="Paid when" note={`Statements follow the plan's ${b.plan.payFreq.toLowerCase()} cycle and are paid ${inp.setup.payLag} month later. ${b.plan.paidAtSigning < 1 ? `${fmt(b.plan.paidAtSigning, 'pct')} is paid at signing and the rest once the first invoice is paid.` : ''}`}>
        <table className="tbl"><thead><tr><th style={{ textAlign: 'left' }}>Month</th><th>Paid without the deal</th><th>Paid with the deal</th><th>Difference</th></tr></thead>
          <tbody>{Array.from({ length: m.N }, (_, i) => i).filter((i) => Math.abs(a.cash[i] - b.cash[i]) > 0.5).map((i) => <tr key={i}><td>{monthLabel(i, inp.setup.firstFY)}</td><td className="num">{fmt(b.cash[i], 'cur')}</td><td className="num">{fmt(a.cash[i], 'cur')}</td><td className="num"><b>{fmt(a.cash[i] - b.cash[i], 'cur')}</b></td></tr>)}</tbody></table>
      </Card>
    </Page>
  )
}

export function Scenarios() {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const res = useMemo(() => runScenarios(inp), [inp])
  const ae = inp.plans.find((p) => p.role === 'AE')
  const curves = Array.from({ length: 51 }, (_, i) => { const a = i / 20; const o: Record<string, number> = { a: Math.round(a * 100) }; if (ae) o['Current plan'] = Math.round(payoutAt(a, ae) * 1000) / 10; inp.scenarios.forEach((s) => { o[s.name] = Math.round(payoutAt(a, s) * 1000) / 10 }); return o })
  const colors = [C.navy, C.gold, C.blue, C.green]
  return (
    <Page title="Plan Design Scenarios" sub="Try different AE payout curves, caps and kickers on the same deals before you roll out next year's plan." kind="calc">
      <Card title="Results on this year's deals">
        <div className="scroll"><table className="tbl wide">
          <thead><tr><th>Scenario</th><th>Variable earned</th><th>% of target</th><th>Cost of sales</th><th>AE effective rate</th><th>Commission expense</th><th>vs current</th></tr></thead>
          <tbody>{res.map((s, i) => <tr key={s.name} className={i === 0 ? 'out-row' : ''}><td>{s.name}</td><td className="num">{fmt(s.k.variable, 'cur')}</td><td className="num">{fmt(s.k.payoutPct, 'pct')}</td><td className="num">{fmt(s.k.costOfSales, 'pct')}</td><td className="num">{fmt(s.k.aeEffRate, 'pct')}</td><td className="num">{fmt(s.k.expense, 'cur')}</td><td className="num">{i ? fmt(s.k.variable - res[0].k.variable, 'cur') : ''}</td></tr>)}</tbody>
        </table></div>
      </Card>
      <div className="chart-grid">
        <Card title="Payout curves" note="Payout as % of target variable by attainment. Steeper lines above 100% reward over-performance; caps flatten the top.">
          <ResponsiveContainer width="100%" height={280}>
            <LineChart data={curves} margin={{ right: 16 }}>
              <CartesianGrid stroke="#E6EAF0" />
              <XAxis dataKey="a" type="number" domain={[0, 250]} ticks={[0, 50, 100, 150, 200, 250]} tick={axis} tickFormatter={(v) => `${v}%`} />
              <YAxis tick={axis} tickFormatter={(v) => `${v}%`} />
              <Tooltip formatter={(v) => `${v}%`} labelFormatter={(l) => `Attainment ${l}%`} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <ReferenceLine x={100} stroke={C.grey} strokeDasharray="4 3" />
              {['Current plan', ...inp.scenarios.map((s) => s.name)].map((n, i) => <Line key={n} dataKey={n} stroke={colors[i % 4]} strokeWidth={i ? 2 : 3} dot={false} strokeDasharray={i ? '6 3' : undefined} />)}
            </LineChart>
          </ResponsiveContainer>
        </Card>
        <Card title="Variable cost by scenario">
          <ResponsiveContainer width="100%" height={280}>
            <BarChart data={res.map((s) => ({ name: s.name.length > 28 ? s.name.slice(0, 26) + '…' : s.name, v: Math.round(s.k.variable) }))} margin={{ top: 20 }}>
              <CartesianGrid vertical={false} stroke="#E6EAF0" />
              <XAxis dataKey="name" tick={{ ...axis, fontSize: 11 }} interval={0} />
              <YAxis tick={axis} tickFormatter={(v) => money(v)} />
              <Tooltip formatter={(v) => money(Number(v))} />
              <Bar dataKey="v" fill={C.navy} barSize={56} radius={[3, 3, 0, 0]} label={{ position: 'top', fontSize: 12, fill: C.navy, formatter: (v: unknown) => money(Number(v)) }} />
            </BarChart>
          </ResponsiveContainer>
        </Card>
      </div>
      {inp.scenarios.map((s, si) => (
        <Card key={s.id} title={s.name}>
          <div className="grid2">
            <table className="tbl form">
              <thead><tr><th>From attainment</th><th>Rate multiplier</th><th /></tr></thead>
              <tbody>{s.tiers.map((t, k) => <tr key={k}>
                <td><NumIn value={t.from} f="pct" onChange={(v) => up((d) => { d.scenarios[si].tiers[k].from = v ?? 0; d.scenarios[si].tiers.sort((a, b) => a.from - b.from) })} /></td>
                <td><NumIn value={t.mult} f="num2" onChange={(v) => up((d) => { d.scenarios[si].tiers[k].mult = v ?? 0 })} /></td>
                <td>{s.tiers.length > 1 && <button className="icon" onClick={() => up((d) => { d.scenarios[si].tiers.splice(k, 1) })}>✕</button>}</td></tr>)}</tbody>
            </table>
            <div className="form-grid">
              <label>Cap (blank = uncapped)<NumIn value={s.cap} f="pct" allowBlank onChange={(v) => up((d) => { d.scenarios[si].cap = v })} /></label>
              <label>Multi-year kicker<NumIn value={s.multiYearKicker} f="pct" onChange={(v) => up((d) => { d.scenarios[si].multiYearKicker = v ?? 0 })} /></label>
              <label>Prepay kicker<NumIn value={s.prepayKicker} f="pct" onChange={(v) => up((d) => { d.scenarios[si].prepayKicker = v ?? 0 })} /></label>
            </div>
          </div>
          {s.tiers.length < MAX_TIERS && <button className="btn btn-light" style={{ marginTop: 8 }} onClick={() => up((d) => { const l = d.scenarios[si].tiers.at(-1)!; d.scenarios[si].tiers.push({ from: l.from + 0.25, mult: l.mult + 0.5 }) })}>+ Add tier</button>}
        </Card>
      ))}
    </Page>
  )
}

export function LinkView({ m }: { m: Model }) {
  const inp = useStore((x) => x.inputs), up = useUpdate()
  const file = useRef<HTMLInputElement>(null)
  const [res, setRes] = useState<ImportResult | null>(null)
  const [mode, setMode] = useState<'Replace' | 'Add'>('Replace')
  const read = async (f: File) => setRes(importBookings(inp, await f.text()))
  const slug = inp.setup.company.replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '')
  return (
    <Page title="SaaS Operating Model Link" sub="Bring bookings in from the SaaS operating model, and send the commission schedule back to its P&L and balance sheet." kind="data">
      <div className="chart-grid">
        <Card title="1. Import bookings by rep" note="In the SaaS operating model, open Customers and use 'Bookings by rep (CSV)'. Reps are matched by name or roster ID. You can also fill in the template by hand or export it from your CRM.">
          <div className="toolbar">
            <button className="btn btn-primary" onClick={() => file.current?.click()}>Choose CSV file</button>
            <button className="btn btn-light" onClick={() => saveAs(new Blob([bookingsTemplate(inp)], { type: 'text/csv' }), 'Bookings_by_rep_template.csv')}>Download template</button>
            <input ref={file} type="file" accept=".csv,text/csv" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) read(f); e.target.value = '' }} />
          </div>
          {res && (
            <div>
              <p><Badge ok={res.deals.length > 0}>{res.deals.length} deals read</Badge> {res.problems.length > 0 && <Badge ok={false}>{res.problems.length} rows to check</Badge>}</p>
              {res.problems.length > 0 && <ul className="small">{res.problems.slice(0, 8).map((p) => <li key={p}>{p}</li>)}</ul>}
              {res.deals.length > 0 && <div className="toolbar">
                <SelectIn value={mode} options={['Replace', 'Add'] as const} onChange={(v) => setMode(v as 'Replace' | 'Add')} />
                <button className="btn btn-primary" onClick={() => { up((d) => { d.deals = renumber(mode === 'Replace' ? res.deals : [...d.deals, ...res.deals]) }); setRes(null) }}>{mode === 'Replace' ? 'Replace all deals' : 'Add to current deals'}</button>
              </div>}
            </div>
          )}
          <p className="note">Columns: Customer, Type (New / Expansion / Renewal), Rep, Close date, ACV, Term months; optional Split rep, Split %, SDR, Prepaid, Paid date, Cancelled, Product.</p>
        </Card>
        <Card title="2. Send commissions to the operating model" note="In the SaaS operating model, open Assumptions and import this file under 'Sales commissions'. It replaces the Sales team's flat bonus in the months it covers: commission expense goes to the P&L (account 6020) and the cash follows this payout timing; the unpaid amount, net of deferred commissions, sits in accrued expenses.">
          <div className="toolbar">
            <button className="btn btn-primary" onClick={() => saveAs(new Blob([commissionSchedule(m)], { type: 'text/csv' }), `${slug}_Commission_Schedule.csv`)}>⬇ Commission schedule (CSV)</button>
          </div>
          <table className="tbl"><thead><tr><th style={{ textAlign: 'left' }}>Fiscal year</th><th>Expense</th><th>Paid</th><th>Deferred (year end)</th><th>Accrued (year end)</th></tr></thead>
            <tbody>{[0, 1].map((y) => <tr key={y}><td>FY {inp.setup.firstFY + y}</td><td className="num">{fmt(fySum(m.co.expense, y), 'cur')}</td><td className="num">{fmt(fySum(m.co.cash, y), 'cur')}</td><td className="num">{fmt(m.co.assetClose[y * 12 + 11], 'cur')}</td><td className="num">{fmt(m.co.accrued[y * 12 + 11], 'cur')}</td></tr>)}</tbody></table>
        </Card>
      </div>
      <Card title="How the two models fit together">
        <ol>
          <li>The SaaS operating model owns customers, ARR and the bookings plan by rep. Its sample company (Sample SaaS Co.), reps and 2026 customers are the same ones used here.</li>
          <li>This calculator turns those bookings into credit, attainment, payouts and statements for every rep, with the plan rules finance and sales agreed.</li>
          <li>The commission schedule goes back to the operating model, so its P&L shows commission expense after ASC 340-40 and its balance sheet carries deferred and accrued commissions, while cash flow shows what was actually paid.</li>
        </ol>
      </Card>
    </Page>
  )
}
