export type DataRole =
  | 'source_screenshot'
  | 'income_detail'
  | 'ad_cost'
  | 'settlement'
  | 'server_fee'

export type ValidationStage =
  | 'source_vs_income_summary'
  | 'source_vs_income_rows'
  | 'income_vs_settlement'
  | 'server_fee'

export type Severity = 'error' | 'warning' | 'info'

export interface SourceRef {
  fileName: string
  sheetName: string
  row?: number
  column?: string
  imageName?: string
}

export interface NormalizedIncomeRow {
  id: string
  game: string
  channel: string
  month: string
  grossCents: number
  bookedIncomeCents: number
  feeCents: number
  shareRatio: number
  shareIncomeCents: number
  source: SourceRef
}

export interface NormalizedCostRow {
  id: string
  game: string
  channel: string
  month: string
  costCents: number
  source: SourceRef
}

export interface SettlementRow {
  id: string
  month: string
  grossCents: number
  incomeCents: number
  adCostCents: number
  netProfitCents: number
  shareRatio: number
  shareAmountCents: number
  serverFeeCents: number
  partnerSettlementCents: number
  priorSettledCents: number
  currentSettlementCents: number
  source: SourceRef
}

export interface MonthSummary {
  month: string
  grossCents: number
  incomeCents: number
  adCostCents: number
  netProfitCents: number
  shareRatio: number
  shareAmountCents: number
  serverFeeCents: number
  partnerSettlementCents: number
  priorSettledCents: number
  currentSettlementCents: number
}

export interface ValidationIssue {
  id: string
  stage: ValidationStage
  severity: Severity
  month?: string
  game?: string
  channel?: string
  field: string
  expected?: string | number
  actual?: string | number
  expectedCents?: number
  actualCents?: number
  diffCents?: number
  message: string
  source?: SourceRef
}

export interface ValidationInput {
  sourceRows: NormalizedIncomeRow[]
  incomeRows: NormalizedIncomeRow[]
  costRows: NormalizedCostRow[]
  serverFeeRows?: NormalizedCostRow[]
  settlementRows: SettlementRow[]
  includeServerFee: boolean
  toleranceCents: number
}

export interface ValidationResult {
  status: 'pass' | 'fail' | 'warning'
  issues: ValidationIssue[]
  monthSummaries: MonthSummary[]
  sourceSummaryRows: MonthSummary[]
}
