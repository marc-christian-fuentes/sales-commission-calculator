import { type ReactNode } from 'react'
import { DateIn, NumIn, SelectIn, TextIn } from './ui'

export function Seg<T extends string>({ value, options, onChange, light = true }: { value: T; options: readonly T[]; onChange: (v: T) => void; light?: boolean }) {
  return <div className={`seg ${light ? 'light' : ''}`}>{options.map((o) => <button key={o} className={o === value ? 'on' : ''} onClick={() => onChange(o)}>{o}</button>)}</div>
}

export interface Col<T> { key: keyof T & string; label: string; type: 'text' | 'num' | 'pct' | 'date' | 'select' | 'bool' | 'int'; options?: readonly string[]; blank?: boolean; w?: number; nullable?: boolean; cls?: string }

/** Editable list (customers, people, expense items...). */
export function EditTable<T extends { id: string }>({ rows, cols, onChange, onDelete, onAdd, extra, addLabel = '+ Add row', rowClass }: {
  rows: T[]; cols: Col<T>[]; onChange: (id: string, key: keyof T, v: unknown) => void; onDelete?: (id: string) => void; onAdd?: () => void
  extra?: { label: string; render: (r: T) => ReactNode }[]; addLabel?: string; rowClass?: (r: T) => string
}) {
  return (
    <>
      <div className="scroll tall">
        <table className="tbl wide form">
          <thead><tr>{cols.map((c) => <th key={c.key} style={{ textAlign: 'left' }}>{c.label}</th>)}{extra?.map((e) => <th key={e.label} style={{ textAlign: 'left' }}>{e.label}</th>)}{onDelete && <th />}</tr></thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.id} className={rowClass?.(r) ?? ''}>
                {cols.map((c) => {
                  const v = r[c.key] as unknown
                  const set = (x: unknown) => onChange(r.id, c.key, x)
                  let el: ReactNode
                  if (c.type === 'text') el = <TextIn value={(v as string) ?? ''} onChange={set} title={c.label} />
                  else if (c.type === 'date') el = <DateIn value={(v as string) ?? ''} onChange={set} title={c.label} />
                  else if (c.type === 'select') el = <SelectIn value={(v as string) ?? ''} options={c.options ?? []} onChange={set} blank={c.blank} title={c.label} />
                  else if (c.type === 'bool') el = <input type="checkbox" checked={!!v} onChange={(e) => set(e.target.checked)} aria-label={c.label} />
                  else el = <NumIn value={(v as number | null) ?? null} f={c.type === 'pct' ? 'pct' : 'num'} allowBlank={c.nullable} onChange={(x) => set(x === null && !c.nullable ? 0 : x)} title={c.label} />
                  return <td key={c.key} className={c.cls} style={c.w ? { minWidth: c.w } : undefined}>{el}</td>
                })}
                {extra?.map((e) => <td key={e.label} className="nowrap">{e.render(r)}</td>)}
                {onDelete && <td><button className="icon" title="Delete row" onClick={() => onDelete(r.id)}>✕</button></td>}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {onAdd && <div style={{ marginTop: 10 }}><button className="btn btn-light" onClick={onAdd}>{addLabel}</button></div>}
    </>
  )
}

export const newId = (p: string) => `${p}${Date.now().toString(36)}${Math.floor(Math.random() * 1e4)}`
