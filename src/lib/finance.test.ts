import { describe, expect, it } from 'vitest'
import { normalizeMonthKey } from './date'
import { excelRoundToCents, formatCents, parseAmountToCents } from './money'
import { validateFinanceData } from './validator'
import type {
  NormalizedCostRow,
  NormalizedIncomeRow,
  SettlementRow,
} from './types'

describe('money normalization', () => {
  it('parses finance amounts to exact cents', () => {
    expect(parseAmountToCents('1,234.50')).toBe(123450)
    expect(parseAmountToCents('-44.8')).toBe(-4480)
    expect(parseAmountToCents('')).toBe(0)
    expect(parseAmountToCents(null)).toBe(0)
  })

  it('formats cents and applies Excel-style two-decimal rounding', () => {
    expect(formatCents(-4480)).toBe('-44.80')
    expect(excelRoundToCents(8407089, 0.5)).toBe(4203545)
    expect(excelRoundToCents(7958127, 0.5)).toBe(3979064)
  })
})

describe('month normalization', () => {
  it('normalizes dates, date strings, and Excel serial numbers to yyyy-mm', () => {
    expect(normalizeMonthKey(new Date('2026-03-15T00:00:00'))).toBe('2026-03')
    expect(normalizeMonthKey('2026-03-01 00:00:00')).toBe('2026-03')
    expect(normalizeMonthKey(46023)).toBe('2026-01')
  })
})

describe('financial validation', () => {
  const incomeRows: NormalizedIncomeRow[] = [
    {
      id: 'income-jan-a',
      game: '豪宅修复日记',
      channel: '微信流量主收入',
      month: '2026-01',
      grossCents: 8575492,
      bookedIncomeCents: 4045043,
      feeCents: 0,
      shareRatio: 0.5,
      shareIncomeCents: 4287746,
      source: { fileName: 'settlement.xlsx', sheetName: '收入明细', row: 2 },
    },
    {
      id: 'income-jan-b',
      game: '豪宅修复日记',
      channel: '微信流量主收入',
      month: '2026-01',
      grossCents: 8183778,
      bookedIncomeCents: 3860273,
      feeCents: 0,
      shareRatio: 0.5,
      shareIncomeCents: 4091889,
      source: { fileName: 'settlement.xlsx', sheetName: '收入明细', row: 3 },
    },
  ]

  const sourceRows: NormalizedIncomeRow[] = [
    { ...incomeRows[0], id: 'source-jan-a' },
    { ...incomeRows[1], id: 'source-jan-b', shareIncomeCents: 4091800 },
  ]

  const costRows: NormalizedCostRow[] = [
    {
      id: 'cost-jan',
      game: '豪宅修复日记',
      channel: '流量主广告金',
      month: '2026-01',
      costCents: -4480,
      source: { fileName: 'settlement.xlsx', sheetName: '广告金', row: 2 },
    },
  ]

  it('reports screenshot summary and row-level differences', () => {
    const result = validateFinanceData({
      sourceRows,
      incomeRows,
      costRows: [],
      settlementRows: [],
      includeServerFee: false,
      toleranceCents: 0,
    })

    expect(result.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          stage: 'source_vs_income_summary',
          field: '分成收入（含税）',
          expectedCents: 8379546,
          actualCents: 8379635,
          diffCents: 89,
        }),
        expect.objectContaining({
          stage: 'source_vs_income_rows',
          field: '分成收入（含税）',
          expectedCents: 4091800,
          actualCents: 4091889,
          diffCents: 89,
        }),
      ]),
    )
  })

  it('recalculates month settlement with signed ad cost and flags mismatches exactly', () => {
    const settlementRows: SettlementRow[] = [
      {
        id: 'settle-jan',
        month: '2026-01',
        grossCents: 16759270,
        incomeCents: 8379635,
        adCostCents: -4480,
        netProfitCents: 8384115,
        shareRatio: 0.5,
        shareAmountCents: 4192058,
        serverFeeCents: 0,
        partnerSettlementCents: 4192058,
        priorSettledCents: 4192058,
        currentSettlementCents: 0,
        source: { fileName: 'settlement.xlsx', sheetName: '结算单', row: 3 },
      },
    ]

    const result = validateFinanceData({
      sourceRows: [],
      incomeRows,
      costRows,
      settlementRows,
      includeServerFee: false,
      toleranceCents: 0,
    })

    expect(result.monthSummaries).toEqual([
      expect.objectContaining({
        month: '2026-01',
        grossCents: 16759270,
        incomeCents: 8379635,
        adCostCents: -4480,
        netProfitCents: 8384115,
        shareAmountCents: 4192058,
      }),
    ])
    expect(result.issues).toEqual([])
  })
})
