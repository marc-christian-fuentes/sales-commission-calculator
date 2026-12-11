// Month helpers. Month index 0 = first month of the first fiscal year (January, calendar fiscal year).
export const NEVER = 999

export function ymOf(iso: string): [number, number] { return [Number(iso.slice(0, 4)), Number(iso.slice(5, 7))] }
/** Month index of a date, or NEVER when blank. Can be negative or past the horizon. */
export function idxOf(iso: string, firstFY: number): number {
  if (!iso) return NEVER
  const [y, m] = ymOf(iso)
  return (y - firstFY) * 12 + (m - 1)
}
export const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
export function monthLabel(i: number, firstFY: number) { const y = firstFY + Math.floor(i / 12); return `${MONTHS[((i % 12) + 12) % 12]}-${String(y).slice(2)}` }
export function monthEndIso(i: number, firstFY: number) {
  const y = firstFY + Math.floor(i / 12), m = (i % 12) + 1
  const d = new Date(Date.UTC(y, m, 0)).getUTCDate()
  return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`
}
export function monthStartIso(i: number, firstFY: number) {
  const y = firstFY + Math.floor(i / 12), m = (i % 12) + 1
  return `${y}-${String(m).padStart(2, '0')}-01`
}
/** Excel serial date for an ISO date (1900 system). */
export function excelSerial(iso: string): number {
  const [y, m, d] = iso.split('-').map(Number)
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000)
}
export function addMonthsIso(iso: string, n: number) {
  const [y, m] = ymOf(iso), d = Number(iso.slice(8, 10)) || 1
  const t = y * 12 + (m - 1) + n, yy = Math.floor(t / 12), mm = (t % 12) + 1
  const last = new Date(Date.UTC(yy, mm, 0)).getUTCDate()
  return `${yy}-${String(mm).padStart(2, '0')}-${String(Math.min(d, last)).padStart(2, '0')}`
}
