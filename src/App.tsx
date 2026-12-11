import { useEffect, useMemo, useState } from 'react'
import { idxOf, monthLabel } from './model/dates'
import { runModel } from './model/engine'
import { useStore } from './store'
import { ActivityView, DealsView, DisputesView, PlansView, RosterView, SetupView, SpiffsView } from './views/Inputs'
import { AscView, ChecksView, Dashboard, PayoutSchedule, RepStatement } from './views/Outputs'
import { Estimator, LinkView, Scenarios } from './views/Tools'

const NAV: { group: string; items: [string, string][] }[] = [
  { group: 'Inputs', items: [['setup', 'Setup'], ['plans', 'Compensation Plans'], ['roster', 'Sales Roster'], ['deals', 'Deals'], ['spiffs', 'SPIFFs'], ['activity', 'SDR Activity'], ['disputes', 'Dispute Log']] },
  { group: 'Outputs', items: [['dashboard', 'Dashboard'], ['statement', 'Rep Statement'], ['schedule', 'Payout Schedule'], ['asc', 'Expense & ASC 340-40'], ['checks', 'Checks']] },
  { group: 'Tools', items: [['estimator', 'What-if Estimator'], ['scenarios', 'Plan Design Scenarios'], ['link', 'SaaS Model Link']] },
]
const ALL = NAV.flatMap((g) => g.items.map(([k]) => k))
const fromHash = () => { const h = location.hash.replace('#', ''); return ALL.includes(h) ? h : 'dashboard' }

export default function App() {
  const inputs = useStore((s) => s.inputs), reset = useStore((s) => s.reset)
  const [tab, setTab] = useState(fromHash)
  const [dl, setDl] = useState(false)
  const download = async () => {
    setDl(true)
    try { const { downloadWorkbook } = await import('./export/download'); await downloadWorkbook(inputs) } finally { setDl(false) }
  }
  const m = useMemo(() => runModel(inputs), [inputs])
  const bad = m.checks.filter((c) => !c.ok).length
  useEffect(() => { const f = () => setTab(fromHash()); window.addEventListener('hashchange', f); return () => window.removeEventListener('hashchange', f) }, [])
  const go = (t: string) => { location.hash = t; setTab(t); window.scrollTo({ top: 0 }) }
  const s = inputs.setup
  return (
    <div className="app">
      <header className="hero">
        <div className="wrap">
          <div className="eyebrow">Interactive model · Sales compensation</div>
          <h1>Sales Commission Calculator</h1>
          <p>Plans, quotas and payout curves for AEs, SDRs, account managers, CSMs and managers. Every deal credited, every statement traceable, clawbacks and draws handled, and ASC 340-40 commission accounting built in.</p>
          <div className="hero-actions">
            <button className="btn btn-primary" onClick={download} disabled={dl}>{dl ? 'Building workbook…' : '⬇ Download Excel model'}</button>
            <button className="btn btn-ghost" onClick={() => { if (confirm('Reset every input to the sample data? Your edits in this browser will be lost.')) reset() }}>Reset to sample data</button>
            <span className="hero-badge">{s.company} · {inputs.reps.length} reps · {inputs.deals.length} deals · actuals to {monthLabel(idxOf(s.asOf, s.firstFY), s.firstFY)} · <button className={`health ${bad ? 'bad' : 'ok'}`} onClick={() => go('checks')}>{bad ? `${bad} check${bad > 1 ? 's' : ''} to review` : '✓ All checks pass'}</button></span>
          </div>
        </div>
      </header>
      <div className="wrap">
        <div className="layout">
          <nav className="sidenav" aria-label="Model pages">
            {NAV.map((g) => (
              <div key={g.group} className="navgroup">
                <div className="navlabel">{g.group}</div>
                {g.items.map(([k, label]) => <button key={k} className={`navitem ${tab === k ? 'active' : ''}`} aria-current={tab === k ? 'page' : undefined} onClick={() => go(k)}>{label}</button>)}
              </div>
            ))}
            <p className="navnote">Edits are saved in this browser only. Download the model to keep or share a copy.</p>
          </nav>
          <main className="main">
            {tab === 'setup' && <SetupView />}
            {tab === 'plans' && <PlansView />}
            {tab === 'roster' && <RosterView m={m} />}
            {tab === 'deals' && <DealsView />}
            {tab === 'spiffs' && <SpiffsView />}
            {tab === 'activity' && <ActivityView />}
            {tab === 'disputes' && <DisputesView m={m} />}
            {tab === 'dashboard' && <Dashboard m={m} go={go} />}
            {tab === 'statement' && <RepStatement m={m} />}
            {tab === 'schedule' && <PayoutSchedule m={m} />}
            {tab === 'asc' && <AscView m={m} />}
            {tab === 'checks' && <ChecksView m={m} />}
            {tab === 'estimator' && <Estimator m={m} />}
            {tab === 'scenarios' && <Scenarios />}
            {tab === 'link' && <LinkView m={m} />}
          </main>
        </div>
        <footer className="foot"><span>Illustrative model for planning. All companies, people and figures are fictional. Not tax or accounting advice.</span></footer>
      </div>
    </div>
  )
}
