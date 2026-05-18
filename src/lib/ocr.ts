import { createWorker } from 'tesseract.js'
import { normalizeMonthKey } from './date'
import { parseAmountToCents } from './money'
import type { NormalizedIncomeRow, SourceRef } from './types'
import type { SheetImage } from './workbook'

export interface OcrDraftRow {
  id: string
  game: string
  channel: string
  month: string
  gross: string
  bookedIncome: string
  fee: string
  shareRatio: string
  shareIncome: string
  confirmed: boolean
  rawText: string
  source: SourceRef
}

export async function recognizeImageText(image: SheetImage): Promise<string> {
  const worker = await createWorker('chi_sim+eng')
  try {
    const result = await worker.recognize(image.dataUrl)
    return result.data.text
  } finally {
    await worker.terminate()
  }
}

export function draftRowsFromOcrText(
  rawText: string,
  image: SheetImage,
  defaults: { game?: string; channel?: string } = {},
): OcrDraftRow[] {
  const lines = rawText
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)

  return lines.flatMap((line, index) => {
    const amounts = line.match(/-?\d[\d,]*(?:\.\d+)?/g) ?? []
    const month = normalizeMonthKey(line)
    if (!month || amounts.length === 0) {
      return []
    }

    const [gross = '', bookedIncome = '', fee = '', shareIncome = amounts.at(-1) ?? ''] = amounts
    return [
      {
        id: `${image.id}:ocr:${index}`,
        game: defaults.game ?? '',
        channel: defaults.channel ?? image.sheetName,
        month,
        gross,
        bookedIncome,
        fee,
        shareRatio: '0',
        shareIncome,
        confirmed: false,
        rawText: line,
        source: {
          fileName: image.fileName,
          sheetName: image.sheetName,
          imageName: image.name,
        },
      },
    ]
  })
}

export function ocrDraftToIncomeRow(row: OcrDraftRow): NormalizedIncomeRow | null {
  if (!row.confirmed || !row.month) {
    return null
  }

  return {
    id: row.id,
    game: row.game,
    channel: row.channel,
    month: row.month,
    grossCents: parseAmountToCents(row.gross),
    bookedIncomeCents: parseAmountToCents(row.bookedIncome),
    feeCents: parseAmountToCents(row.fee),
    shareRatio: Number(row.shareRatio) || 0,
    shareIncomeCents: parseAmountToCents(row.shareIncome),
    source: row.source,
  }
}
