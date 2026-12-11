// Shared building blocks: input cells, output cells, section headers, KPI tiles.
import { useState, type ReactNode } from 'react'
import type { Fmt } from './format'
import { editText, fmt, parseInput } from './format'

/** Editable number cell. Shows the formatted value; switches to raw text while editing. */
export function NumIn({ value, f, onChange, allowBlank = false, width, kind = 'input', title }: {
  value: number | null; f: Fmt; onChange: (v: number | null) => void; allowBlank?: boolean; width?: number; kind?: 'input' | 'data'; title?: string
}) {
  const [draft, setDraft] = useState<string | null>(null)
  const commit = () => {
    if (draft === null) return
    const v = parseInput(draft, f)
    if (v !== null || allowBlank) onChange(v)
    setDraft(null)
  }
  return (
    <input
      className={`cell-in ${kind}`}
      style={width ? { width } : undefined}
      inputMode="decimal"
      title={title}
      aria-label={title}
      value={draft ?? (value === null ? '' : value === 0 ? (f === 'pct' ? '0.0%' : f === 'cur' ? '$0' : '0') : fmt(value, f))}
      onFocus={(e) => { setDraft(editText(value, f)); requestAnimationFrame(() => e.target.select()) }}
      onChange={(e) => setDraft(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); if (e.key === 'Escape') { setDraft(null); (e.target as HTMLInputElement).blur() } }}
    />
  )
}

export function TextIn({ value, onChange, width, kind = 'input', title }: { value: string; onChange: (v: string) => void; width?: number; kind?: 'input' | 'data'; title?: string }) {
  const [draft, setDraft] = useState<string | null>(null)
  return (
    <input className={`cell-in text ${kind}`} style={width ? { width } : undefined} value={draft ?? value} title={title} aria-label={title}
      onFocus={() => setDraft(value)} onChange={(e) => setDraft(e.target.value)}
      onBlur={() => { if (draft !== null && draft !== value) onChange(draft); setDraft(null) }}
      onKeyDown={(e) => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur() }} />
  )
}

export function DateIn({ value, onChange, kind = 'input', title }: { value: string; onChange: (v: string) => void; kind?: 'input' | 'data'; title?: string }) {
  return <input type="date" className={`cell-in date ${kind}`} value={value ?? ''} title={title} aria-label={title} onChange={(e) => onChange(e.target.value)} />
}

export function SelectIn({ value, options, onChange, kind = 'input', blank = false, title }: {
  value: string; options: readonly string[]; onChange: (v: string) => void; kind?: 'input' | 'data'; blank?: boolean; title?: string
}) {
  return (
    <select className={`cell-in select ${kind}`} value={value} title={title} aria-label={title} onChange={(e) => onChange(e.target.value)}>
      {blank && <option value="">(default)</option>}
      {!options.includes(value) && value !== '' && <option value={value}>{value}</option>}
      {options.map((o) => <option key={o} value={o}>{o}</option>)}
    </select>
  )
}

const KIND_LABEL = { output: 'Output', input: 'Input', data: 'Data', calc: 'Helper', check: 'Checks', guide: 'Guide' } as const

export function Page({ title, sub, kind, children, actions }: { title: string; sub: string; kind: 'output' | 'input' | 'data' | 'calc' | 'check' | 'guide'; children: ReactNode; actions?: ReactNode }) {
  return (
    <section className="page">
      <header className="page-head">
        <div>
          <div className="k">{KIND_LABEL[kind]}</div>
          <h1>{title}</h1>
          <p>{sub}</p>
        </div>
        {actions && <div className="page-actions">{actions}</div>}
      </header>
      {children}
    </section>
  )
}

export function Card({ title, children, note, className }: { title?: string; children: ReactNode; note?: ReactNode; className?: string }) {
  return (
    <div className={`card ${className ?? ''}`}>
      {title && <h2>{title}</h2>}
      {children}
      {note && <p className="note">{note}</p>}
    </div>
  )
}

export function Kpi({ label, value, sub, tone }: { label: string; value: string; sub?: string; tone?: 'good' | 'bad' }) {
  return (
    <div className="kpi">
      <div className="kpi-label">{label}</div>
      <div className="kpi-value">{value}</div>
      {sub && <div className={`kpi-sub ${tone ?? ''}`}>{sub}</div>}
    </div>
  )
}

export function Badge({ ok, children }: { ok: boolean | 'info'; children: ReactNode }) {
  return <span className={`badge ${ok === 'info' ? 'info' : ok ? 'ok' : 'bad'}`}>{ok === 'info' ? 'ⓘ ' : ok ? '✓ ' : '! '}{children}</span>
}

/** A read-only number cell with the workbook's formatting. */
export const V = ({ v, f, out }: { v: number; f: Fmt; out?: boolean }) => <td className={`num ${out ? 'out' : ''}`}>{fmt(v, f)}</td>
