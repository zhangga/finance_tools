import { describe, expect, it } from 'vitest'
import {
  normalizeCostRows,
  normalizeIncomeRows,
  normalizeSettlementRows,
} from './normalizer'
import type { SheetData } from './workbook'

const source = { fileName: 'sample.xlsx', sheetName: 'Sheet1' }

function sheet(rows: unknown[][]): SheetData {
  return {
    name: 'Sheet1',
    rows,
    images: [],
    maxCols: Math.max(...rows.map((row) => row.length)),
    maxRows: rows.length,
  }
}

describe('normalizer', () => {
  it('normalizes mapped income detail rows', () => {
    const rows = normalizeIncomeRows(sheet([
      ['游戏名称', '渠道', '账单月份', '流水', '账上收入（不含税）', '手续费', '分成比例', '分成收入（含税）'],
      ['豪宅修复日记', '微信流量主收入', '2026-03-01 00:00:00', '159201.63', '75076.67', '', '0.5', '79581.27'],
    ]), {
      headerRowIndex: 0,
      fields: {
        game: 0,
        channel: 1,
        month: 2,
        gross: 3,
        bookedIncome: 4,
        fee: 5,
        shareRatio: 6,
        shareIncome: 7,
      },
    }, source)

    expect(rows).toEqual([
      expect.objectContaining({
        game: '豪宅修复日记',
        channel: '微信流量主收入',
        month: '2026-03',
        grossCents: 15920163,
        bookedIncomeCents: 7507667,
        feeCents: 0,
        shareRatio: 0.5,
        shareIncomeCents: 7958127,
      }),
    ])
  })

  it('supports signed, inverted, and positive cost modes', () => {
    const data = sheet([
      ['月份', '游戏', '类型', '成本'],
      ['46023', '豪宅修复日记', '广告金', '-44.8'],
    ])

    const base = {
      headerRowIndex: 0,
      fields: { month: 0, game: 1, channel: 2, cost: 3 },
    } as const

    expect(normalizeCostRows(data, { ...base, signMode: 'as_is' }, source)[0].costCents).toBe(-4480)
    expect(normalizeCostRows(data, { ...base, signMode: 'invert' }, source)[0].costCents).toBe(4480)
    expect(normalizeCostRows(data, { ...base, signMode: 'positive_cost' }, source)[0].costCents).toBe(4480)
  })

  it('normalizes settlement rows from mapped final sheet columns', () => {
    const rows = normalizeSettlementRows(sheet([
      ['月份', '流水', '收入', '买量成本', '净利润', '分成比例', '分成金额', '服务器费', '结算分成金额', '往期已结算', '本期结算'],
      ['2026-03-01', '159201.63', '79581.27', '', '79581.27', '0.5', '39790.64', '2697.21', '42487.85', '', '42487.85'],
    ]), {
      headerRowIndex: 0,
      fields: {
        month: 0,
        gross: 1,
        income: 2,
        adCost: 3,
        netProfit: 4,
        shareRatio: 5,
        shareAmount: 6,
        serverFee: 7,
        partnerSettlement: 8,
        priorSettled: 9,
        currentSettlement: 10,
      },
    }, source)

    expect(rows[0]).toEqual(
      expect.objectContaining({
        month: '2026-03',
        incomeCents: 7958127,
        adCostCents: 0,
        serverFeeCents: 269721,
        currentSettlementCents: 4248785,
      }),
    )
  })
})
