// App state: the calculator inputs, saved in this browser so edits survive a refresh.
import { create } from 'zustand'
import { persist, createJSONStorage } from 'zustand/middleware'
import { defaultInputs } from './model/defaults'
import type { Inputs } from './model/types'

interface Store { inputs: Inputs; update: (fn: (d: Inputs) => void) => void; reset: () => void; load: (i: Inputs) => void }
const safe = createJSONStorage(() => ({
  getItem: (k: string) => { try { return localStorage.getItem(k) } catch { return null } },
  setItem: (k: string, v: string) => { try { localStorage.setItem(k, v) } catch { /* full or blocked */ } },
  removeItem: (k: string) => { try { localStorage.removeItem(k) } catch { /* ignore */ } },
}))
export const useStore = create<Store>()(persist((set) => ({
  inputs: defaultInputs(),
  update: (fn) => set((s) => { const d = structuredClone(s.inputs); fn(d); return { inputs: d } }),
  reset: () => set({ inputs: defaultInputs() }),
  load: (i) => set({ inputs: i }),
}), {
  name: 'sales-commission-calculator-v1', version: 1, storage: safe, partialize: (s) => ({ inputs: s.inputs }),
  merge: (p, cur) => {
    const pi = (p as { inputs?: Partial<Inputs> } | undefined)?.inputs
    if (!pi) return cur
    return { ...cur, inputs: { ...cur.inputs, ...pi, setup: { ...cur.inputs.setup, ...(pi.setup ?? {}) } } }
  },
}))
export const useUpdate = () => useStore((s) => s.update)
