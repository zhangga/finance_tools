export function normalizeMonthKey(value: unknown): string {
  const date = coerceDate(value)
  if (!date) {
    return ''
  }

  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  return `${year}-${month}`
}

export function coerceDate(value: unknown): Date | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    return excelSerialToDate(value)
  }

  if (typeof value === 'string') {
    const trimmed = value.trim().replace(/^`/, '')
    if (!trimmed) {
      return null
    }

    if (/^\d+(\.\d+)?$/.test(trimmed)) {
      return excelSerialToDate(Number(trimmed))
    }

    const normalized = trimmed.replace(/\./g, '-').replace(/\//g, '-')
    const chinese = normalized.match(/^(\d{4})年(\d{1,2})月/)
    if (chinese) {
      return new Date(Number(chinese[1]), Number(chinese[2]) - 1, 1)
    }

    const isoLike = normalized.match(/^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?/)
    if (isoLike) {
      return new Date(
        Number(isoLike[1]),
        Number(isoLike[2]) - 1,
        Number(isoLike[3] ?? '1'),
      )
    }

    const parsed = new Date(trimmed)
    if (!Number.isNaN(parsed.getTime())) {
      return parsed
    }
  }

  return null
}

function excelSerialToDate(serial: number): Date {
  const epoch = Date.UTC(1899, 11, 30)
  const millis = Math.round(serial * 24 * 60 * 60 * 1000)
  return new Date(epoch + millis)
}
