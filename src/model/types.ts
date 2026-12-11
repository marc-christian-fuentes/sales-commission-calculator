// Inputs for the sales commission calculator. Everything the engine needs lives here and is saved in the browser.

export const ROLES = ['AE', 'SDR', 'AM', 'CSM', 'Manager'] as const
export type Role = (typeof ROLES)[number]

/** What a measure is paid on. Each maps to one or two credit categories in the credit ledger. */
export const SOURCES = ['New ACV', 'Expansion ACV', 'New + Expansion ACV', 'Renewal ACV', 'Sourced ACV', 'Team ACV', 'Meetings'] as const
export type Source = (typeof SOURCES)[number]
export const CATEGORIES = ['New', 'Expansion', 'Renewal', 'Sourced', 'Team'] as const
export type Category = (typeof CATEGORIES)[number]
export const SOURCE_CATS: Record<Source, [Category | '', Category | '']> = {
  'New ACV': ['New', ''], 'Expansion ACV': ['Expansion', ''], 'New + Expansion ACV': ['New', 'Expansion'],
  'Renewal ACV': ['Renewal', ''], 'Sourced ACV': ['Sourced', ''], 'Team ACV': ['Team', ''], Meetings: ['', ''],
}

export const DEAL_TYPES = ['New', 'Expansion', 'Renewal'] as const
export type DealType = (typeof DEAL_TYPES)[number]
export const PRODUCTS = ['Platform', 'Platform + Analytics', 'Analytics add-on', 'Services'] as const
export const CREDIT_BASES = ['Year-1 ACV', 'Average ACV', 'TCV'] as const
export type CreditBasis = (typeof CREDIT_BASES)[number]
export const PAY_FREQS = ['Monthly', 'Quarterly'] as const
export const CLAWBACK_METHODS = ['Full', 'Prorated'] as const
export const DRAW_TYPES = ['None', 'Recoverable', 'Non-recoverable'] as const
export const DISPUTE_STATUS = ['Open', 'Approved', 'Rejected'] as const
export const REGIONS = ['North America', 'EMEA', 'APAC', 'LATAM'] as const

export const MAX_TIERS = 5
export const N_MONTHS = 24

export interface Tier { from: number; mult: number }   // attainment lower bound (1 = 100%) and rate multiplier for the band
export interface Measure { source: Source; weight: number; quota: number }

export interface Plan {
  id: string; name: string; role: Role
  ote: number; variablePct: number                    // target variable = OTE x variable %
  measures: Measure[]                                 // one or two; weights add to 100%
  tiers: Tier[]                                       // marginal bands, applied like tax brackets
  cap: number | null                                  // attainment counted up to this (e.g. 3 = 300%); blank = uncapped
  payFreq: (typeof PAY_FREQS)[number]
  creditBasis: CreditBasis
  stepUpCredit: boolean                               // ramp deals: credit each year's ACV increase at the anniversary
  multiYearKicker: number                             // extra commission, % of ACV per contract year beyond the first
  prepayKicker: number                                // extra commission, % of ACV when the customer prepays
  clawbackMonths: number; clawbackMethod: (typeof CLAWBACK_METHODS)[number]
  paidAtSigning: number                               // share of a deal's commission paid at close; rest when the first invoice is paid
  capitalize: boolean                                 // ASC 340-40: capitalize as a cost to obtain a contract
}

export interface Rep {
  id: string; name: string; planId: string; managerId: string; region: string
  start: string; end: string; rampMonths: number
  quota1: number | null; quota2: number | null; ote: number | null   // blank = plan default
  drawType: (typeof DRAW_TYPES)[number]; drawMonthly: number; drawMonths: number
}

export interface Deal {
  id: string; customer: string; type: DealType; product: string
  close: string; owner: string; splitRep: string; splitPct: number; sdr: string
  acv: number; termMonths: number; rampPct: number; prepaid: boolean
  paidDate: string                                    // first invoice paid; blank = not yet paid
  cancelDate: string                                  // customer cancelled; blank = active
}

export interface Spiff {
  id: string; name: string; from: string; to: string
  dealType: 'Any' | DealType; product: string; minAcv: number; minTermMonths: number
  amount: number; pctAcv: number
}

export interface Dispute {
  id: string; repId: string; dealId: string; raised: string; reason: string
  amount: number; status: (typeof DISPUTE_STATUS)[number]; resolved: string; resolution: string
}

export interface Scenario { id: string; name: string; tiers: Tier[]; cap: number | null; multiYearKicker: number; prepayKicker: number }

export interface Setup {
  company: string; firstFY: number; asOf: string; currency: 'USD'
  payLag: number                                      // months between statement and payroll
  payrollTaxPct: number                               // employer taxes on commissions (capitalized with them)
  amortMonths: number                                 // ASC 340-40 period for new and expansion commissions
  renewalAmortMonths: number                          // 12 or less = practical expedient (expensed)
  recoveryCap: number                                 // max share of a statement used to recover clawbacks and draws
  disputeDays: number
}

export interface Inputs {
  setup: Setup
  plans: Plan[]
  reps: Rep[]
  deals: Deal[]
  spiffs: Spiff[]
  meetings: Record<string, number[]>                  // SDR qualified meetings by month
  disputes: Dispute[]
  scenarios: Scenario[]
}
