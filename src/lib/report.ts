import ExcelJS from 'exceljs'
import { formatCents } from './money'
import type { NormalizedIncomeRow, ValidationResult } from './types'

export interface ReportContext {
  title: string
  generatedAt: Date
  mappings: Array<{
    role: string
    fileName: string
    sheetName: string
    columns: string
  }>
  ocrRows: NormalizedIncomeRow[]
}

export async function buildValidationReportWorkbook(
  result: ValidationResult,
  context: ReportContext,
): Promise<Blob> {
  const workbook = new ExcelJS.Workbook()
  workbook.creator = 'Finance Validator'
  workbook.created = context.generatedAt
  workbook.modified = context.generatedAt

  addSummarySheet(workbook, result, context)
  addMappingsSheet(workbook, context)
  addOcrSheet(workbook, context)
  addIssuesSheet(workbook, result)
  addMonthSummarySheet(workbook, result)
  addNotesSheet(workbook)

  const buffer = await workbook.xlsx.writeBuffer()
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

export function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = fileName
  link.click()
  URL.revokeObjectURL(url)
}

function addSummarySheet(
  workbook: ExcelJS.Workbook,
  result: ValidationResult,
  context: ReportContext,
) {
  const sheet = workbook.addWorksheet('运行摘要')
  sheet.columns = [
    { header: '项目', key: 'name', width: 28 },
    { header: '内容', key: 'value', width: 42 },
  ]
  sheet.addRows([
    { name: '报告标题', value: context.title },
    { name: '生成时间', value: context.generatedAt.toLocaleString() },
    { name: '校验状态', value: result.status === 'pass' ? '通过' : '存在差异' },
    { name: '差异数量', value: result.issues.length },
    { name: '月度汇总数量', value: result.monthSummaries.length },
    { name: 'OCR确认行数', value: context.ocrRows.length },
  ])
  styleHeader(sheet)
}

function addMappingsSheet(workbook: ExcelJS.Workbook, context: ReportContext) {
  const sheet = workbook.addWorksheet('文件与字段映射')
  sheet.columns = [
    { header: '数据角色', key: 'role', width: 22 },
    { header: '文件', key: 'fileName', width: 36 },
    { header: 'Sheet', key: 'sheetName', width: 28 },
    { header: '字段映射', key: 'columns', width: 70 },
  ]
  sheet.addRows(context.mappings)
  styleHeader(sheet)
}

function addOcrSheet(workbook: ExcelJS.Workbook, context: ReportContext) {
  const sheet = workbook.addWorksheet('OCR确认数据')
  sheet.columns = [
    { header: '游戏', key: 'game', width: 18 },
    { header: '渠道', key: 'channel', width: 24 },
    { header: '账单月份', key: 'month', width: 14 },
    { header: '流水', key: 'gross', width: 16 },
    { header: '账上收入', key: 'bookedIncome', width: 16 },
    { header: '手续费', key: 'fee', width: 14 },
    { header: '分成比例', key: 'shareRatio', width: 12 },
    { header: '分成收入', key: 'shareIncome', width: 16 },
    { header: '来源', key: 'source', width: 42 },
  ]
  sheet.addRows(
    context.ocrRows.map((row) => ({
      game: row.game,
      channel: row.channel,
      month: row.month,
      gross: formatCents(row.grossCents),
      bookedIncome: formatCents(row.bookedIncomeCents),
      fee: formatCents(row.feeCents),
      shareRatio: row.shareRatio,
      shareIncome: formatCents(row.shareIncomeCents),
      source: `${row.source.fileName} / ${row.source.sheetName}${row.source.imageName ? ` / ${row.source.imageName}` : ''}`,
    })),
  )
  styleHeader(sheet)
}

function addIssuesSheet(workbook: ExcelJS.Workbook, result: ValidationResult) {
  const sheet = workbook.addWorksheet('差异明细')
  sheet.columns = [
    { header: '阶段', key: 'stage', width: 24 },
    { header: '级别', key: 'severity', width: 10 },
    { header: '月份', key: 'month', width: 12 },
    { header: '游戏', key: 'game', width: 18 },
    { header: '渠道', key: 'channel', width: 24 },
    { header: '字段', key: 'field', width: 24 },
    { header: '期望值', key: 'expected', width: 18 },
    { header: '实际值', key: 'actual', width: 18 },
    { header: '差异', key: 'diff', width: 18 },
    { header: '说明', key: 'message', width: 58 },
    { header: '来源', key: 'source', width: 42 },
  ]
  sheet.addRows(
    result.issues.map((issue) => ({
      stage: issue.stage,
      severity: issue.severity,
      month: issue.month ?? '',
      game: issue.game ?? '',
      channel: issue.channel ?? '',
      field: issue.field,
      expected:
        issue.expectedCents === undefined ? issue.expected ?? '' : formatCents(issue.expectedCents),
      actual: issue.actualCents === undefined ? issue.actual ?? '' : formatCents(issue.actualCents),
      diff: issue.diffCents === undefined ? '' : formatCents(issue.diffCents),
      message: issue.message,
      source: issue.source
        ? `${issue.source.fileName} / ${issue.source.sheetName}${issue.source.row ? ` / 第${issue.source.row}行` : ''}`
        : '',
    })),
  )
  styleHeader(sheet)
}

function addMonthSummarySheet(workbook: ExcelJS.Workbook, result: ValidationResult) {
  const sheet = workbook.addWorksheet('月度重算')
  sheet.columns = [
    { header: '月份', key: 'month', width: 12 },
    { header: '流水', key: 'gross', width: 16 },
    { header: '收入', key: 'income', width: 16 },
    { header: '买量成本', key: 'adCost', width: 16 },
    { header: '净利润', key: 'netProfit', width: 16 },
    { header: '分成比例', key: 'shareRatio', width: 12 },
    { header: '分成金额', key: 'shareAmount', width: 16 },
    { header: '服务器费', key: 'serverFee', width: 16 },
    { header: '结算分成金额', key: 'partnerSettlement', width: 18 },
    { header: '往期已结算', key: 'priorSettled', width: 16 },
    { header: '本期结算', key: 'currentSettlement', width: 16 },
  ]
  sheet.addRows(
    result.monthSummaries.map((row) => ({
      month: row.month,
      gross: formatCents(row.grossCents),
      income: formatCents(row.incomeCents),
      adCost: formatCents(row.adCostCents),
      netProfit: formatCents(row.netProfitCents),
      shareRatio: row.shareRatio,
      shareAmount: formatCents(row.shareAmountCents),
      serverFee: formatCents(row.serverFeeCents),
      partnerSettlement: formatCents(row.partnerSettlementCents),
      priorSettled: formatCents(row.priorSettledCents),
      currentSettlement: formatCents(row.currentSettlementCents),
    })),
  )
  styleHeader(sheet)
}

function addNotesSheet(workbook: ExcelJS.Workbook) {
  const sheet = workbook.addWorksheet('口径说明')
  sheet.columns = [{ header: '说明', key: 'note', width: 110 }]
  sheet.addRows([
    { note: 'v1 仅处理本地 Excel；腾讯文档需先下载为 Excel 后导入。' },
    { note: '金额统一转换为分进行整数计算，默认容忍差异为 0 元。' },
    { note: '买量成本按映射时选择的符号模式汇总，默认使用源表原符号。' },
    { note: '分成金额按 Excel ROUND(净利润 * 分成比例, 2) 口径四舍五入。' },
    { note: 'OCR 行必须人工确认后才参与截图源数据与收入明细校验。' },
  ])
  styleHeader(sheet)
}

function styleHeader(sheet: ExcelJS.Worksheet) {
  sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } }
  sheet.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF243447' },
  }
  sheet.views = [{ state: 'frozen', ySplit: 1 }]
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: sheet.columnCount },
  }
}
