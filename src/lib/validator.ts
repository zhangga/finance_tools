import { centsDiff, excelRoundToCents, isOutsideTolerance } from './money'
import type {
  MonthSummary,
  NormalizedIncomeRow,
  ValidationInput,
  ValidationIssue,
  ValidationResult,
} from './types'

const comparableIncomeFields: Array<{
  label: string
  key: keyof Pick<
    NormalizedIncomeRow,
    'grossCents' | 'bookedIncomeCents' | 'feeCents' | 'shareIncomeCents'
  >
}> = [
  { label: '流水', key: 'grossCents' },
  { label: '账上收入（不含税）', key: 'bookedIncomeCents' },
  { label: '手续费', key: 'feeCents' },
  { label: '分成收入（含税）', key: 'shareIncomeCents' },
]

export function validateFinanceData(input: ValidationInput): ValidationResult {
  const issues: ValidationIssue[] = []
  const sourceGroups = groupIncomeRows(input.sourceRows)
  const incomeGroups = groupIncomeRows(input.incomeRows)
  const sourceSummaryRows = Array.from(sourceGroups.values())
  const monthSummaries = buildMonthSummaries(input)

  if (input.sourceRows.length > 0) {
    compareSourceSummary({
      sourceGroups,
      incomeGroups,
      toleranceCents: input.toleranceCents,
      issues,
    })

    compareSourceRows({
      sourceRows: input.sourceRows,
      incomeRows: input.incomeRows,
      toleranceCents: input.toleranceCents,
      issues,
    })
  }

  compareSettlements({
    expectedRows: monthSummaries,
    settlementRows: input.settlementRows,
    includeServerFee: input.includeServerFee,
    toleranceCents: input.toleranceCents,
    issues,
  })

  return {
    status: issues.some((issue) => issue.severity === 'error')
      ? 'fail'
      : issues.length
        ? 'warning'
        : 'pass',
    issues,
    monthSummaries,
    sourceSummaryRows,
  }
}

function buildMonthSummaries(input: ValidationInput): MonthSummary[] {
  const byMonth = new Map<string, MonthSummary>()

  for (const row of input.incomeRows) {
    const item = ensureMonth(byMonth, row.month)
    item.grossCents += row.grossCents
    item.incomeCents += row.shareIncomeCents
    if (!item.shareRatio && row.shareRatio) {
      item.shareRatio = row.shareRatio
    }
  }

  for (const row of input.costRows) {
    const item = ensureMonth(byMonth, row.month)
    item.adCostCents += row.costCents
  }

  if (input.includeServerFee) {
    for (const row of input.serverFeeRows ?? []) {
      const item = ensureMonth(byMonth, row.month)
      item.serverFeeCents += row.costCents
    }
  }

  for (const row of input.settlementRows) {
    const item = ensureMonth(byMonth, row.month)
    if (!item.shareRatio && row.shareRatio) {
      item.shareRatio = row.shareRatio
    }
    item.priorSettledCents = row.priorSettledCents
    if (input.includeServerFee && (input.serverFeeRows ?? []).length === 0) {
      item.serverFeeCents = row.serverFeeCents
    }
  }

  for (const item of byMonth.values()) {
    item.netProfitCents = item.incomeCents - item.adCostCents
    item.shareAmountCents = excelRoundToCents(item.netProfitCents, item.shareRatio || 0)
    item.partnerSettlementCents = item.shareAmountCents + item.serverFeeCents
    item.currentSettlementCents = item.partnerSettlementCents - item.priorSettledCents
  }

  return Array.from(byMonth.values()).sort((a, b) => a.month.localeCompare(b.month))
}

function compareSourceSummary(params: {
  sourceGroups: Map<string, MonthSummary>
  incomeGroups: Map<string, MonthSummary>
  toleranceCents: number
  issues: ValidationIssue[]
}) {
  const keys = new Set([...params.sourceGroups.keys(), ...params.incomeGroups.keys()])
  for (const key of keys) {
    const source = params.sourceGroups.get(key)
    const income = params.incomeGroups.get(key)
    const [game, channel, month] = key.split('|||')

    if (!source || !income) {
      params.issues.push({
        id: issueId('source_vs_income_summary', key, 'missing'),
        stage: 'source_vs_income_summary',
        severity: 'error',
        game,
        channel,
        month,
        field: '来源匹配',
        expected: source ? '截图来源存在' : '截图来源缺失',
        actual: income ? '收入明细存在' : '收入明细缺失',
        message: '截图确认数据和收入明细缺少对应的汇总项。',
      })
      continue
    }

    compareMoneyFields({
      stage: 'source_vs_income_summary',
      key,
      month,
      game,
      channel,
      expected: source,
      actual: income,
      fields: [
        { label: '流水', expectedKey: 'grossCents', actualKey: 'grossCents' },
        { label: '分成收入（含税）', expectedKey: 'incomeCents', actualKey: 'incomeCents' },
      ],
      toleranceCents: params.toleranceCents,
      issues: params.issues,
      messagePrefix: '截图确认数据与收入明细汇总不一致',
    })
  }
}

function compareSourceRows(params: {
  sourceRows: NormalizedIncomeRow[]
  incomeRows: NormalizedIncomeRow[]
  toleranceCents: number
  issues: ValidationIssue[]
}) {
  const incomeByKey = new Map(params.incomeRows.map((row) => [incomeRowKey(row), row]))
  for (const source of params.sourceRows) {
    const actual = incomeByKey.get(incomeRowKey(source))
    if (!actual) {
      params.issues.push({
        id: issueId('source_vs_income_rows', source.id, 'missing'),
        stage: 'source_vs_income_rows',
        severity: 'warning',
        month: source.month,
        game: source.game,
        channel: source.channel,
        field: '逐行匹配',
        expected: '截图确认行',
        actual: '未匹配',
        message: '截图确认行没有找到可逐行匹配的收入明细。',
        source: source.source,
      })
      continue
    }

    for (const field of comparableIncomeFields) {
      const diffCents = centsDiff(Number(source[field.key]), Number(actual[field.key]))
      if (!isOutsideTolerance(diffCents, params.toleranceCents)) {
        continue
      }

      params.issues.push({
        id: issueId('source_vs_income_rows', source.id, field.key),
        stage: 'source_vs_income_rows',
        severity: 'error',
        month: source.month,
        game: source.game,
        channel: source.channel,
        field: field.label,
        expectedCents: Number(source[field.key]),
        actualCents: Number(actual[field.key]),
        diffCents,
        message: `截图确认行与收入明细逐行字段不一致：${field.label}`,
        source: actual.source,
      })
    }
  }
}

function compareSettlements(params: {
  expectedRows: MonthSummary[]
  settlementRows: import('./types').SettlementRow[]
  includeServerFee: boolean
  toleranceCents: number
  issues: ValidationIssue[]
}) {
  const settlementByMonth = new Map(params.settlementRows.map((row) => [row.month, row]))
  const fields: Array<{
    label: string
    expectedKey: keyof MonthSummary
    actualKey: keyof import('./types').SettlementRow
  }> = [
    { label: '流水', expectedKey: 'grossCents', actualKey: 'grossCents' },
    { label: '收入', expectedKey: 'incomeCents', actualKey: 'incomeCents' },
    { label: '买量成本', expectedKey: 'adCostCents', actualKey: 'adCostCents' },
    { label: '净利润', expectedKey: 'netProfitCents', actualKey: 'netProfitCents' },
    { label: '爱谱雷分成金额', expectedKey: 'shareAmountCents', actualKey: 'shareAmountCents' },
    { label: '和爱谱雷结算分成金额', expectedKey: 'partnerSettlementCents', actualKey: 'partnerSettlementCents' },
    { label: '本期结算金额', expectedKey: 'currentSettlementCents', actualKey: 'currentSettlementCents' },
  ]

  if (params.includeServerFee) {
    fields.splice(5, 0, {
      label: '米娅应分摊服务器费用',
      expectedKey: 'serverFeeCents',
      actualKey: 'serverFeeCents',
    })
  }

  for (const expected of params.expectedRows) {
    const actual = settlementByMonth.get(expected.month)
    if (!actual) {
      params.issues.push({
        id: issueId('income_vs_settlement', expected.month, 'missing'),
        stage: 'income_vs_settlement',
        severity: 'error',
        month: expected.month,
        field: '月份',
        expected: expected.month,
        actual: '结算单缺失',
        message: '收入明细汇总月份没有对应结算单行。',
      })
      continue
    }

    compareMoneyFields({
      stage: 'income_vs_settlement',
      key: expected.month,
      month: expected.month,
      expected,
      actual,
      fields,
      toleranceCents: params.toleranceCents,
      issues: params.issues,
      source: actual.source,
      messagePrefix: '收入明细重算结果与结算单不一致',
    })
  }
}

function groupIncomeRows(rows: NormalizedIncomeRow[]): Map<string, MonthSummary> {
  const groups = new Map<string, MonthSummary>()
  for (const row of rows) {
    const key = incomeGroupKey(row)
    const item = ensureMonth(groups, key)
    item.month = row.month
    item.grossCents += row.grossCents
    item.incomeCents += row.shareIncomeCents
    item.shareRatio = row.shareRatio || item.shareRatio
  }
  return groups
}

function ensureMonth(map: Map<string, MonthSummary>, key: string): MonthSummary {
  const existing = map.get(key)
  if (existing) {
    return existing
  }

  const item: MonthSummary = {
    month: key,
    grossCents: 0,
    incomeCents: 0,
    adCostCents: 0,
    netProfitCents: 0,
    shareRatio: 0,
    shareAmountCents: 0,
    serverFeeCents: 0,
    partnerSettlementCents: 0,
    priorSettledCents: 0,
    currentSettlementCents: 0,
  }
  map.set(key, item)
  return item
}

function compareMoneyFields(params: {
  stage: ValidationIssue['stage']
  key: string
  month?: string
  game?: string
  channel?: string
  expected: object
  actual: object
  fields: Array<{ label: string; expectedKey: string; actualKey: string }>
  toleranceCents: number
  issues: ValidationIssue[]
  messagePrefix: string
  source?: import('./types').SourceRef
}) {
  const expectedRecord = params.expected as Record<string, unknown>
  const actualRecord = params.actual as Record<string, unknown>
  for (const field of params.fields) {
    const expectedCents = Number(expectedRecord[field.expectedKey] ?? 0)
    const actualCents = Number(actualRecord[field.actualKey] ?? 0)
    const diffCents = centsDiff(expectedCents, actualCents)

    if (!isOutsideTolerance(diffCents, params.toleranceCents)) {
      continue
    }

    params.issues.push({
      id: issueId(params.stage, params.key, field.label),
      stage: params.stage,
      severity: 'error',
      month: params.month,
      game: params.game,
      channel: params.channel,
      field: field.label,
      expectedCents,
      actualCents,
      diffCents,
      message: `${params.messagePrefix}：${field.label}`,
      source: params.source,
    })
  }
}

function incomeGroupKey(row: NormalizedIncomeRow): string {
  return [row.game, row.channel, row.month].join('|||')
}

function incomeRowKey(row: NormalizedIncomeRow): string {
  return [
    row.game,
    row.channel,
    row.month,
    row.grossCents,
    row.bookedIncomeCents,
    row.feeCents,
  ].join('|||')
}

function issueId(stage: string, key: string, field: string): string {
  return `${stage}:${key}:${field}`
}
