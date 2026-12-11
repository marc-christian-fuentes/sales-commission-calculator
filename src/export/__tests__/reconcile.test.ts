// Builds the Excel model, recalculates it in LibreOffice, and checks every rep's monthly payouts and the
// ASC 340-40 schedule against the web engine to the dollar.
import { execFileSync } from 'node:child_process'
import { mkdirSync, rmSync } from 'node:fs'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import { defaultInputs } from '../../model/defaults'
import { runModel, type Model } from '../../model/engine'
import type { Inputs } from '../../model/types'
import { buildWorkbook } from '../buildModel'
import { MCOL } from '../xl'

const hasLO = (() => { try { execFileSync('which', ['soffice']); return true } catch { return false } })()
const val = (c: ExcelJS.Cell) => { const v = c.value as unknown; if (v && typeof v === 'object' && 'formula' in (v as object)) return (v as { result?: unknown }).result ?? 0; return v }

export async function recalc(inp: Inputs, tag: string) {
  const model = runModel(inp)
  const wb = await buildWorkbook(inp, model)
  const dir = `/tmp/recon-${tag}`
  rmSync(dir, { recursive: true, force: true }); mkdirSync(`${dir}/out`, { recursive: true })
  await wb.xlsx.writeFile(`${dir}/m.xlsx`)
  execFileSync('bash', ['tools/recalc.sh', `${dir}/m.xlsx`, `${dir}/out`], { timeout: 300000 })
  const out = new ExcelJS.Workbook()
  await out.xlsx.readFile(`${dir}/out/m.xlsx`)
  return { model, out }
}

export function compare(model: Model, out: ExcelJS.Workbook) {
  const errs: string[] = []
  const row = (ws: ExcelJS.Worksheet, r: number) => Array.from({ length: model.N }, (_, m) => Number(val(ws.getCell(r, MCOL + m)) ?? 0))
  const cmp = (label: string, xs: number[], ys: number[]) => {
    for (let m = 0; m < model.N; m++) if (!Number.isFinite(xs[m]) || Math.abs(xs[m] - ys[m]) > Math.max(1, Math.abs(ys[m]) * 1e-6)) { errs.push(`${label} m${m}: excel ${xs[m]} vs web ${ys[m]}`); return }
  }
  const calc = out.getWorksheet('Calc')!
  const keyed = new Map<string, number>()
  calc.eachRow((r, i) => { const id = r.getCell(3).value, k = r.getCell(4).value; if (typeof id === 'string' && typeof k === 'string') keyed.set(`${id}|${k}`, i) })
  for (const rc of model.reps) {
    const id = rc.rep.id
    const pairs: [string, number[]][] = [['m1credit', rc.measures[0]?.credit], ['m1att', rc.measures[0]?.att], ['m1earned', rc.measures[0]?.earned], ['m2earned', rc.measures[1]?.earned ?? []], ['extras', rc.extras], ['gross', rc.gross],
      ['holds', rc.holds.map((v) => -v)], ['releases', rc.releases], ['forfeits', rc.forfeits], ['claw', rc.clawbacks], ['topUp', rc.topUp], ['recCb', rc.recCb], ['recDraw', rc.recDraw], ['statement', rc.statement], ['cash', rc.cash], ['capA', rc.capA], ['capB', rc.capB]]
    for (const [k, arr] of pairs) {
      const r = keyed.get(`${id}|${k}`)
      if (!r) { errs.push(`${id} ${k}: missing row`); continue }
      cmp(`${rc.rep.name} ${k}`, row(calc, r), Array.from({ length: model.N }, (_, m) => (arr ?? [])[m] ?? 0))
    }
  }
  const asc = out.getWorksheet('ASC 340-40')!
  const ak = new Map<string, number>()
  asc.eachRow((r, i) => { const k = r.getCell(4).value; if (typeof k === 'string') ak.set(k, i) })
  const co = model.co
  for (const [k, arr] of [['expense', co.expense], ['close', co.assetClose], ['wo', co.writeoffs], ['cash', co.cash], ['accrued', co.accrued]] as [string, number[]][]) {
    const r = ak.get(k); if (!r) { errs.push(`ASC ${k} missing`); continue }
    cmp(`ASC ${k}`, row(asc, r), arr)
  }
  const checks: string[] = []
  out.getWorksheet('Checks')!.eachRow((r) => { if (val(r.getCell(4)) === 'CHECK') checks.push(String(r.getCell(2).value)) })
  out.eachSheet((sh) => sh.eachRow((r) => r.eachCell((cell) => {
    const v = val(cell) as unknown
    const e = v && typeof v === 'object' && 'error' in (v as object) ? String((v as { error: string }).error) : typeof v === 'string' && /^#(REF|VALUE|DIV|NAME|N\/A|NUM)/.test(v) ? v : null
    if (e && errs.length < 20) errs.push(`${sh.name}!${cell.address}: ${e}`)
  })))
  return { errs, checks }
}

describe.skipIf(!hasLO)('Excel export reconciles to the web engine', () => {
  const cases: [string, (i: Inputs) => void][] = [
    ['sample data', () => {}],
    ['TCV basis, quarterly AEs, full clawbacks, renewals capitalized, no lag', (i) => {
      const ae = i.plans.find((p) => p.role === 'AE')!
      ae.creditBasis = 'TCV'; ae.payFreq = 'Quarterly'; ae.clawbackMethod = 'Full'; ae.cap = null; ae.paidAtSigning = 0.5
      i.setup.renewalAmortMonths = 24; i.setup.payLag = 0; i.setup.recoveryCap = 0.25
      i.reps.find((r) => r.id === 'R05')!.drawType = 'Non-recoverable'; Object.assign(i.reps.find((r) => r.id === 'R05')!, { drawMonthly: 5000, drawMonths: 4, start: '2026-01-01' })
    }],
  ]
  for (const [name, mod] of cases) {
    it(name, async () => {
      const inp = defaultInputs(); mod(inp)
      const { model, out } = await recalc(inp, name.slice(0, 6).replace(/\W/g, ''))
      const { errs, checks } = compare(model, out)
      expect(errs).toEqual([])
      expect(checks).toEqual([])
    }, 300000)
  }
})
