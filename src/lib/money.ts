export function parseAmountToCents(value: unknown): number {
  if (value === null || value === undefined || value === '') {
    return 0
  }

  if (typeof value === 'number') {
    return Math.round(value * 100)
  }

  const normalized = String(value)
    .trim()
    .replace(/^`/, '')
    .replace(/[,\s￥¥元]/g, '')
    .replace(/[()]/g, (char) => (char === '(' ? '-' : ''))

  if (!normalized || normalized === '-' || normalized === '--') {
    return 0
  }

  const parsed = Number(normalized.replace(/[^0-9.+-]/g, ''))
  if (!Number.isFinite(parsed)) {
    return 0
  }

  return Math.round(parsed * 100)
}

export function formatCents(cents: number): string {
  const sign = cents < 0 ? '-' : ''
  const absolute = Math.abs(cents)
  return `${sign}${Math.floor(absolute / 100)}.${String(absolute % 100).padStart(2, '0')}`
}

export function excelRoundToCents(cents: number, ratio: number): number {
  const rawCents = cents * ratio
  const sign = rawCents < 0 ? -1 : 1
  return sign * Math.floor(Math.abs(rawCents) + 0.5 + 1e-9)
}

export function centsDiff(expectedCents: number, actualCents: number): number {
  return actualCents - expectedCents
}

export function isOutsideTolerance(diffCents: number, toleranceCents: number): boolean {
  return Math.abs(diffCents) > toleranceCents
}
