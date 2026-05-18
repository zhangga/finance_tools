import JSZip from 'jszip'
import * as XLSX from '@e965/xlsx'

export interface SheetImage {
  id: string
  fileName: string
  sheetName: string
  name: string
  mimeType: string
  dataUrl: string
  width?: number
  height?: number
}

export interface SheetData {
  name: string
  rows: unknown[][]
  images: SheetImage[]
  maxRows: number
  maxCols: number
}

export interface ParsedWorkbook {
  id: string
  fileName: string
  fileType: 'xlsx' | 'xls' | 'other'
  sheets: SheetData[]
  warnings: string[]
  sourceBuffer?: ArrayBuffer
}

export async function parseWorkbookFile(file: File): Promise<ParsedWorkbook> {
  const buffer = await file.arrayBuffer()
  return parseWorkbookArrayBuffer(file.name, buffer)
}

export async function parseWorkbookArrayBuffer(
  fileName: string,
  buffer: ArrayBuffer,
): Promise<ParsedWorkbook> {
  const fileType = detectFileType(fileName)
  const warnings: string[] = []
  const workbook = XLSX.read(buffer, {
    type: 'array',
    bookSheets: true,
  })

  if (fileType === 'xls') {
    warnings.push('旧版 .xls 仅支持结构化单元格读取；如需读取内嵌截图，请先另存为 .xlsx。')
  }

  const sheets: SheetData[] = workbook.SheetNames.map((name) => ({
    name,
    rows: [],
    maxRows: 0,
    maxCols: 0,
    images: [],
  }))

  return {
    id: `${fileName}:${buffer.byteLength}:${Date.now()}`,
    fileName,
    fileType,
    sheets,
    warnings,
    sourceBuffer: buffer,
  }
}

export async function hydrateWorkbookRows(
  workbook: ParsedWorkbook,
  sheetNames = workbook.sheets.map((sheet) => sheet.name),
): Promise<ParsedWorkbook> {
  if (!workbook.sourceBuffer || sheetNames.length === 0) {
    return workbook
  }

  const parsed = XLSX.read(workbook.sourceBuffer, {
    type: 'array',
    cellDates: true,
    cellFormula: true,
    cellNF: true,
    sheets: sheetNames,
  })
  const updatedSheets = workbook.sheets.map((sheet) => {
    if (!sheetNames.includes(sheet.name)) {
      return sheet
    }
    const worksheet = parsed.Sheets[sheet.name]
    if (!worksheet) {
      return sheet
    }
    const rows = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: null,
      blankrows: false,
      raw: true,
    })
    const range = worksheet['!ref'] ? XLSX.utils.decode_range(worksheet['!ref']) : null
    return {
      ...sheet,
      rows,
      maxRows: range ? range.e.r + 1 : rows.length,
      maxCols: range ? range.e.c + 1 : Math.max(0, ...rows.map((row) => row.length)),
    }
  })

  return {
    ...workbook,
    sheets: updatedSheets,
  }
}

export async function hydrateWorkbookImages(workbook: ParsedWorkbook): Promise<ParsedWorkbook> {
  if (workbook.fileType !== 'xlsx' || !workbook.sourceBuffer) {
    return workbook
  }

  const imagesBySheet = await extractXlsxImages(workbook.fileName, workbook.sourceBuffer)
  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) => ({
      ...sheet,
      images: imagesBySheet.get(sheet.name) ?? sheet.images,
    })),
  }
}

async function extractXlsxImages(
  fileName: string,
  buffer: ArrayBuffer,
): Promise<Map<string, SheetImage[]>> {
  const zip = await JSZip.loadAsync(buffer)
  const sheetParts = await getSheetParts(zip)
  const result = new Map<string, SheetImage[]>()

  for (const sheetPart of sheetParts) {
    const relPath = relsPath(sheetPart.path)
    const relFile = zip.file(relPath)
    if (!relFile) {
      continue
    }

    const sheetRels = parseRelationships(await relFile.async('text'))
    const drawingRels = sheetRels.filter((rel) => rel.type.includes('/drawing'))
    for (const drawingRel of drawingRels) {
      const drawingPath = resolvePartTarget(sheetPart.path, drawingRel.target)
      const drawingFile = zip.file(drawingPath)
      if (!drawingFile) {
        continue
      }

      const drawingXml = await drawingFile.async('text')
      const embedIds = extractDrawingEmbedIds(drawingXml)
      const drawingRelFile = zip.file(relsPath(drawingPath))
      if (!drawingRelFile) {
        continue
      }

      const mediaRels = parseRelationships(await drawingRelFile.async('text'))
      for (const embedId of embedIds) {
        const mediaRel = mediaRels.find((rel) => rel.id === embedId)
        if (!mediaRel) {
          continue
        }

        const mediaPath = resolvePartTarget(drawingPath, mediaRel.target)
        const mediaFile = zip.file(mediaPath)
        if (!mediaFile) {
          continue
        }

        const mimeType = mimeFromPath(mediaPath)
        const base64 = await mediaFile.async('base64')
        const image: SheetImage = {
          id: `${fileName}:${sheetPart.name}:${mediaPath}`,
          fileName,
          sheetName: sheetPart.name,
          name: mediaPath.split('/').at(-1) ?? mediaPath,
          mimeType,
          dataUrl: `data:${mimeType};base64,${base64}`,
        }
        const list = result.get(sheetPart.name) ?? []
        list.push(image)
        result.set(sheetPart.name, list)
      }
    }
  }

  return result
}

async function getSheetParts(zip: JSZip): Promise<Array<{ name: string; path: string }>> {
  const workbookXml = await zip.file('xl/workbook.xml')?.async('text')
  const workbookRelsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('text')
  if (!workbookXml || !workbookRelsXml) {
    return []
  }

  const workbookDoc = parseXml(workbookXml)
  const workbookRels = parseRelationships(workbookRelsXml)
  const sheets = Array.from(workbookDoc.getElementsByTagName('sheet'))
  return sheets.flatMap((sheet) => {
    const name = sheet.getAttribute('name')
    const relId = sheet.getAttribute('r:id')
    const rel = workbookRels.find((item) => item.id === relId)
    if (!name || !rel) {
      return []
    }
    return [{ name, path: resolvePartTarget('xl/workbook.xml', rel.target) }]
  })
}

function parseRelationships(xml: string) {
  const doc = parseXml(xml)
  return Array.from(doc.getElementsByTagName('Relationship')).map((node) => ({
    id: node.getAttribute('Id') ?? '',
    target: node.getAttribute('Target') ?? '',
    type: node.getAttribute('Type') ?? '',
  }))
}

function extractDrawingEmbedIds(xml: string): string[] {
  const doc = parseXml(xml)
  const nodes = Array.from(doc.getElementsByTagName('a:blip'))
  return nodes
    .map((node) => node.getAttribute('r:embed') ?? node.getAttribute('embed') ?? '')
    .filter(Boolean)
}

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml')
}

function relsPath(partPath: string): string {
  const parts = partPath.split('/')
  const fileName = parts.pop()
  return `${parts.join('/')}/_rels/${fileName}.rels`
}

function resolvePartTarget(basePartPath: string, target: string): string {
  const base = basePartPath.split('/').slice(0, -1)
  const parts = [...base, ...target.split('/')]
  const normalized: string[] = []
  for (const part of parts) {
    if (!part || part === '.') {
      continue
    }
    if (part === '..') {
      normalized.pop()
    } else {
      normalized.push(part)
    }
  }
  return normalized.join('/')
}

function mimeFromPath(path: string): string {
  const extension = path.split('.').pop()?.toLowerCase()
  if (extension === 'jpg' || extension === 'jpeg') {
    return 'image/jpeg'
  }
  if (extension === 'gif') {
    return 'image/gif'
  }
  if (extension === 'webp') {
    return 'image/webp'
  }
  return 'image/png'
}

function detectFileType(fileName: string): ParsedWorkbook['fileType'] {
  const lower = fileName.toLowerCase()
  if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
    return 'xlsx'
  }
  if (lower.endsWith('.xls')) {
    return 'xls'
  }
  return 'other'
}
