import type {
  NormalizedCostRow,
  NormalizedIncomeRow,
  SettlementRow,
  SourceRef,
} from './types'
import type { SheetData } from './workbook'
import { normalizeMonthKey } from './date'
import { parseAmountToCents } from './money'

export type CostSignMode = 'as_is' | 'invert' | 'positive_cost'

export interface IncomeMapping {
  headerRowIndex: number
  fields: {
    game?: number
    channel?: number
    month: number
    gross: number
    bookedIncome?: number
    fee?: number
    shareRatio?: number
    shareIncome: number
  }
}

export interface CostMapping {
  headerRowIndex: number
  signMode: CostSignMode
  fields: {
    month: number
    game?: number
    channel?: number
    cost: number
  }
}

export interface SettlementMapping {
  headerRowIndex: number
  fields: {
    month: number
    gross: number
    income: number
    adCost: number
    netProfit: number
    shareRatio: number
    shareAmount: number
    serverFee?: number
    partnerSettlement: number
    priorSettled: number
    currentSettlement: number
  }
}

export function normalizeIncomeRows(
  sheet: SheetData,
  mapping: IncomeMapping,
  source: Pick<SourceRef, 'fileName' | 'sheetName'>,
): NormalizedIncomeRow[] {
  return dataRows(sheet, mapping.headerRowIndex).flatMap(({ row, rowNumber }, index) => {
    const month = normalizeMonthKey(cell(row, mapping.fields.month))
    const grossCents = parseAmountToCents(cell(row, mapping.fields.gross))
    const shareIncomeCents = parseAmountToCents(cell(row, mapping.fields.shareIncome))
    if (!month || (grossCents === 0 && shareIncomeCents === 0)) {
      return []
    }

    const sourceRef = { ...source, row: rowNumber }
    return [
      {
        id: `${source.fileName}:${source.sheetName}:income:${rowNumber}:${index}`,
        game: textCell(row, mapping.fields.game),
        channel: textCell(row, mapping.fields.channel),
        month,
        grossCents,
        bookedIncomeCents: parseAmountToCents(cell(row, mapping.fields.bookedIncome)),
        feeCents: parseAmountToCents(cell(row, mapping.fields.fee)),
        shareRatio: parseRatio(cell(row, mapping.fields.shareRatio)),
        shareIncomeCents,
        source: sourceRef,
      },
    ]
  })
}

export function normalizeCostRows(
  sheet: SheetData,
  mapping: CostMapping,
  source: Pick<SourceRef, 'fileName' | 'sheetName'>,
): NormalizedCostRow[] {
  return dataRows(sheet, mapping.headerRowIndex).flatMap(({ row, rowNumber }, index) => {
    const month = normalizeMonthKey(cell(row, mapping.fields.month))
    if (!month) {
      return []
    }

    const rawCostCents = parseAmountToCents(cell(row, mapping.fields.cost))
    const costCents =
      mapping.signMode === 'invert'
        ? -rawCostCents
        : mapping.signMode === 'positive_cost'
          ? Math.abs(rawCostCents)
          : rawCostCents

    if (costCents === 0) {
      return []
    }

    return [
      {
        id: `${source.fileName}:${source.sheetName}:cost:${rowNumber}:${index}`,
        game: textCell(row, mapping.fields.game),
        channel: textCell(row, mapping.fields.channel),
        month,
        costCents,
        source: { ...source, row: rowNumber },
      },
    ]
  })
}

export function normalizeSettlementRows(
  sheet: SheetData,
  mapping: SettlementMapping,
  source: Pick<SourceRef, 'fileName' | 'sheetName'>,
): SettlementRow[] {
  return dataRows(sheet, mapping.headerRowIndex).flatMap(({ row, rowNumber }, index) => {
    const month = normalizeMonthKey(cell(row, mapping.fields.month))
    if (!month) {
      return []
    }

    const grossCents = parseAmountToCents(cell(row, mapping.fields.gross))
    const incomeCents = parseAmountToCents(cell(row, mapping.fields.income))
    if (grossCents === 0 && incomeCents === 0) {
      return []
    }

    return [
      {
        id: `${source.fileName}:${source.sheetName}:settlement:${rowNumber}:${index}`,
        month,
        grossCents,
        incomeCents,
        adCostCents: parseAmountToCents(cell(row, mapping.fields.adCost)),
        netProfitCents: parseAmountToCents(cell(row, mapping.fields.netProfit)),
        shareRatio: parseRatio(cell(row, mapping.fields.shareRatio)),
        shareAmountCents: parseAmountToCents(cell(row, mapping.fields.shareAmount)),
        serverFeeCents: parseAmountToCents(cell(row, mapping.fields.serverFee)),
        partnerSettlementCents: parseAmountToCents(cell(row, mapping.fields.partnerSettlement)),
        priorSettledCents: parseAmountToCents(cell(row, mapping.fields.priorSettled)),
        currentSettlementCents: parseAmountToCents(cell(row, mapping.fields.currentSettlement)),
        source: { ...source, row: rowNumber },
      },
    ]
  })
}

export function guessHeaderRowIndex(sheet: SheetData): number {
  const wanted = ['月份', '账单月份', '流水', '收入', '分成']
  const index = sheet.rows.findIndex((row) => {
    const joined = row.map((item) => String(item ?? '')).join('|')
    return wanted.some((word) => joined.includes(word))
  })
  return index >= 0 ? index : 0
}

export function getHeaderOptions(sheet: SheetData, headerRowIndex: number): string[] {
  const row = sheet.rows[headerRowIndex] ?? []
  return row.map((value, index) => {
    const label = String(value ?? '').trim()
    return label || `空列 ${index + 1}`
  })
}

function dataRows(sheet: SheetData, headerRowIndex: number) {
  return sheet.rows
    .slice(headerRowIndex + 1)
    .map((row, index) => ({ row, rowNumber: headerRowIndex + index + 2 }))
    .filter(({ row }) => row.some((value) => value !== null && value !== undefined && value !== ''))
}

function cell(row: unknown[], index: number | undefined): unknown {
  if (index === undefined || index < 0) {
    return undefined
  }
  return row[index]
}

function textCell(row: unknown[], index: number | undefined): string {
  const value = cell(row, index)
  return value === null || value === undefined ? '' : String(value).trim().replace(/^`/, '')
}

function parseRatio(value: unknown): number {
  if (value === null || value === undefined || value === '') {
    return 0
  }
  if (typeof value === 'number') {
    return value > 1 ? value / 100 : value
  }
  const text = String(value).trim().replace(/^`/, '')
  if (text.endsWith('%')) {
    return Number(text.slice(0, -1)) / 100
  }
  const parsed = Number(text)
  if (!Number.isFinite(parsed)) {
    return 0
  }
  return parsed > 1 ? parsed / 100 : parsed
}
