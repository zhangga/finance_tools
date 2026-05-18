import {
  AlertTriangle,
  BookOpen,
  CheckCircle2,
  ClipboardCheck,
  Download,
  FileSpreadsheet,
  Image,
  PlayCircle,
  Plus,
  ServerCog,
  Table2,
  Trash2,
  Upload,
  WandSparkles,
} from 'lucide-react'
import { useMemo, useState } from 'react'
import './App.css'
import {
  type CostMapping,
  type CostSignMode,
  getHeaderOptions,
  guessHeaderRowIndex,
  type IncomeMapping,
  normalizeCostRows,
  normalizeIncomeRows,
  normalizeSettlementRows,
  type SettlementMapping,
} from './lib/normalizer'
import {
  draftRowsFromOcrText,
  ocrDraftToIncomeRow,
  type OcrDraftRow,
  recognizeImageText,
} from './lib/ocr'
import { buildValidationReportWorkbook, downloadBlob } from './lib/report'
import type { DataRole, ValidationResult } from './lib/types'
import {
  hydrateWorkbookImages,
  hydrateWorkbookRows,
  parseWorkbookFile,
  type ParsedWorkbook,
  type SheetData,
  type SheetImage,
} from './lib/workbook'
import { validateFinanceData } from './lib/validator'

type FieldMap = Record<string, number | undefined>

interface RoleAssignment {
  id: string
  role: DataRole
  workbookId: string
  sheetName: string
  headerRowIndex: number
  signMode: CostSignMode
  fields: FieldMap
}

const roleMeta: Record<
  DataRole,
  { title: string; icon: React.ComponentType<{ size?: number }>; description: string }
> = {
  source_screenshot: {
    title: '明细截图',
    icon: Image,
    description: '从内嵌截图提取源数据，OCR 后人工确认。',
  },
  income_detail: {
    title: '收入明细',
    icon: Table2,
    description: '整理后的收入明细，可来自多个 sheet。',
  },
  ad_cost: {
    title: '广告金/买量成本',
    icon: ClipboardCheck,
    description: '买量成本，按映射符号模式汇总。',
  },
  settlement: {
    title: '最终结算单',
    icon: FileSpreadsheet,
    description: '按月汇总的分成结算单。',
  },
  server_fee: {
    title: '服务器费用',
    icon: ServerCog,
    description: '可选，提供后参与最终结算校验。',
  },
}

const roleOrder: DataRole[] = [
  'source_screenshot',
  'income_detail',
  'ad_cost',
  'settlement',
  'server_fee',
]

const fieldLabels: Record<DataRole, Array<{ key: string; label: string; required?: boolean }>> = {
  source_screenshot: [],
  income_detail: [
    { key: 'game', label: '游戏名称' },
    { key: 'channel', label: '渠道' },
    { key: 'month', label: '账单月份', required: true },
    { key: 'gross', label: '流水', required: true },
    { key: 'bookedIncome', label: '账上收入' },
    { key: 'fee', label: '手续费' },
    { key: 'shareRatio', label: '分成比例' },
    { key: 'shareIncome', label: '分成收入', required: true },
  ],
  ad_cost: [
    { key: 'month', label: '月份', required: true },
    { key: 'game', label: '游戏' },
    { key: 'channel', label: '类型/渠道' },
    { key: 'cost', label: '成本金额', required: true },
  ],
  settlement: [
    { key: 'month', label: '月份', required: true },
    { key: 'gross', label: '流水', required: true },
    { key: 'income', label: '收入', required: true },
    { key: 'adCost', label: '买量成本', required: true },
    { key: 'netProfit', label: '净利润', required: true },
    { key: 'shareRatio', label: '分成比例', required: true },
    { key: 'shareAmount', label: '分成金额', required: true },
    { key: 'serverFee', label: '服务器费' },
    { key: 'partnerSettlement', label: '结算分成金额', required: true },
    { key: 'priorSettled', label: '往期已结算', required: true },
    { key: 'currentSettlement', label: '本期结算', required: true },
  ],
  server_fee: [
    { key: 'month', label: '月份', required: true },
    { key: 'game', label: '游戏' },
    { key: 'channel', label: '类型' },
    { key: 'cost', label: '服务器费用', required: true },
  ],
}

const stepLabels = ['上传Excel', 'Sheet映射', 'OCR复核', '运行校验']

const manualSections = [
  {
    title: '准备文件',
    items: [
      '腾讯文档先下载为 Excel；本工具 v1 不直接读取在线文档。',
      '收入明细、买量成本、最终结算单可以在同一个文件，也可以拆在多个文件。',
      '含截图的源数据尽量使用 .xlsx；旧版 .xls 只读取结构化单元格。',
    ],
  },
  {
    title: '映射数据',
    items: [
      '上传后检查自动识别的角色：明细截图、收入明细、广告金/买量成本、最终结算单、服务器费用。',
      '一个角色可以添加多条映射，对应多个文件或多个 sheet。',
      '带星号字段必须选择列；表头行不对时先调整“表头行”。',
    ],
  },
  {
    title: '复核 OCR',
    items: [
      '在 OCR 区点击截图上的识别按钮，或用“新增手工行”补录截图数据。',
      '逐项核对游戏、渠道、月份、流水、账上收入、手续费、比例、分成收入。',
      '只有勾选“确认”的 OCR 行会参与“截图源数据 vs 收入明细”校验。',
    ],
  },
  {
    title: '运行与归档',
    items: [
      '点击“运行校验”后，先看是否发现差异，再查看差异阶段、字段和金额。',
      '差异为分单位整数计算，默认 0 元容忍；一分钱差异也会列出。',
      '需要留档时点击“导出Excel报告”，报告会包含映射、OCR确认数据、差异和月度重算。',
    ],
  },
]

function App() {
  const [workbooks, setWorkbooks] = useState<ParsedWorkbook[]>([])
  const [assignments, setAssignments] = useState<RoleAssignment[]>([])
  const [ocrRows, setOcrRows] = useState<OcrDraftRow[]>([])
  const [result, setResult] = useState<ValidationResult | null>(null)
  const [messages, setMessages] = useState<string[]>([])
  const [isParsing, setIsParsing] = useState(false)
  const [ocrBusyId, setOcrBusyId] = useState<string | null>(null)

  const selectedImages = useMemo(() => {
    return assignments
      .filter((assignment) => assignment.role === 'source_screenshot')
      .flatMap((assignment) => findSheet(workbooks, assignment)?.images ?? [])
  }, [assignments, workbooks])

  const confirmedOcrCount = ocrRows.filter((row) => row.confirmed).length
  const issueCount = result?.issues.length ?? 0

  async function handleFiles(files: FileList | null) {
    if (!files?.length) {
      return
    }

    setIsParsing(true)
    setMessages([])
    setResult(null)
    try {
      const parsed = await Promise.all(Array.from(files).map((file) => parseWorkbookFile(file)))
      const autoAssignments = parsed.flatMap(autoAssignmentsForWorkbook)
      setWorkbooks((current) => [...current, ...parsed])
      setAssignments((current) => [...current, ...autoAssignments])
      setMessages(parsed.flatMap((workbook) => workbook.warnings.map((warning) => `${workbook.fileName}: ${warning}`)))
      window.setTimeout(() => void hydrateWorkbookDetails(parsed, autoAssignments), 50)
    } catch (error) {
      setMessages([`文件解析失败：${String(error)}`])
    } finally {
      setIsParsing(false)
    }
  }

  async function hydrateWorkbookDetails(parsed: ParsedWorkbook[], newAssignments: RoleAssignment[]) {
    const sheetNamesByWorkbook = new Map<string, string[]>()
    for (const assignment of newAssignments) {
      const names = sheetNamesByWorkbook.get(assignment.workbookId) ?? []
      if (!names.includes(assignment.sheetName)) {
        names.push(assignment.sheetName)
      }
      sheetNamesByWorkbook.set(assignment.workbookId, names)
    }

    const withRows = await Promise.all(
      parsed.map((workbook) => hydrateWorkbookRows(workbook, sheetNamesByWorkbook.get(workbook.id) ?? [])),
    )

    setWorkbooks((current) =>
      current.map((workbook) => withRows.find((item) => item.id === workbook.id) ?? workbook),
    )
    setAssignments((current) =>
      current.map((assignment) => {
        const workbook = withRows.find((item) => item.id === assignment.workbookId)
        const sheet = workbook?.sheets.find((item) => item.name === assignment.sheetName)
        if (!sheet || assignment.role === 'source_screenshot') {
          return assignment
        }
        const headerRowIndex = guessHeaderRowIndex(sheet)
        return {
          ...assignment,
          headerRowIndex,
          fields: guessFields(assignment.role, sheet, headerRowIndex),
        }
      }),
    )

    const withImages = await Promise.all(
      withRows.map((workbook) =>
        hydrateWorkbookImages(workbook).catch((error: unknown) => ({
          ...workbook,
          warnings: [...workbook.warnings, `图片提取失败：${String(error)}`],
        })),
      ),
    )
    setWorkbooks((current) =>
      current.map((workbook) => withImages.find((item) => item.id === workbook.id) ?? workbook),
    )
  }

  function addAssignment(role: DataRole) {
    const workbook = workbooks[0]
    const sheet = workbook?.sheets[0]
    if (!workbook || !sheet) {
      setMessages(['请先上传至少一个 Excel 文件。'])
      return
    }
    setAssignments((current) => [...current, createAssignment(role, workbook, sheet)])
  }

  function updateAssignment(id: string, patch: Partial<RoleAssignment>) {
    setAssignments((current) =>
      current.map((assignment) => {
        if (assignment.id !== id) {
          return assignment
        }
        const next = { ...assignment, ...patch }
        const sheet = findSheet(workbooks, next)
        if (patch.workbookId || patch.sheetName || patch.role || patch.headerRowIndex !== undefined) {
          return sheet ? { ...next, fields: guessFields(next.role, sheet, next.headerRowIndex) } : next
        }
        return next
      }),
    )
  }

  function removeAssignment(id: string) {
    setAssignments((current) => current.filter((assignment) => assignment.id !== id))
  }

  async function runOcr(image: SheetImage) {
    setOcrBusyId(image.id)
    try {
      const rawText = await recognizeImageText(image)
      const drafts = draftRowsFromOcrText(rawText, image)
      if (drafts.length === 0) {
        setMessages([`未从 ${image.name} 识别出可直接入表的行，可用“新增手工行”补录。`])
      }
      setOcrRows((current) => [...current.filter((row) => row.source.imageName !== image.name), ...drafts])
    } catch (error) {
      setMessages([`OCR 识别失败：${String(error)}`])
    } finally {
      setOcrBusyId(null)
    }
  }

  function addManualOcrRow() {
    setOcrRows((current) => [
      ...current,
      {
        id: `manual:${Date.now()}`,
        game: '',
        channel: '',
        month: '',
        gross: '',
        bookedIncome: '',
        fee: '',
        shareRatio: '0',
        shareIncome: '',
        confirmed: false,
        rawText: '手工录入',
        source: {
          fileName: '手工录入',
          sheetName: 'OCR复核',
        },
      },
    ])
  }

  function updateOcrRow(id: string, patch: Partial<OcrDraftRow>) {
    setOcrRows((current) => current.map((row) => (row.id === id ? { ...row, ...patch } : row)))
  }

  function runValidation() {
    const input = buildValidationInput()
    setMessages(input.messages)
    setResult(validateFinanceData(input.data))
  }

  async function exportReport() {
    if (!result) {
      return
    }
    const report = await buildValidationReportWorkbook(result, {
      title: '财务表校验报告',
      generatedAt: new Date(),
      mappings: assignments.map((assignment) => ({
        role: roleMeta[assignment.role].title,
        fileName: workbooks.find((workbook) => workbook.id === assignment.workbookId)?.fileName ?? '',
        sheetName: assignment.sheetName,
        columns: Object.entries(assignment.fields)
          .map(([key, value]) => `${key}: ${value === undefined ? '未选' : value + 1}`)
          .join(', '),
      })),
      ocrRows: ocrRows.flatMap((row) => ocrDraftToIncomeRow(row) ?? []),
    })
    downloadBlob(report, `财务表校验报告-${new Date().toISOString().slice(0, 10)}.xlsx`)
  }

  function buildValidationInput() {
    const localMessages: string[] = []
    const sourceRows = ocrRows.flatMap((row) => ocrDraftToIncomeRow(row) ?? [])
    const incomeRows = []
    const costRows = []
    const serverFeeRows = []
    const settlementRows = []

    for (const assignment of assignments) {
      const sheet = findSheet(workbooks, assignment)
      const workbook = workbooks.find((item) => item.id === assignment.workbookId)
      if (!sheet || !workbook) {
        continue
      }
      if (!hasRequiredFields(assignment)) {
        localMessages.push(`${roleMeta[assignment.role].title} / ${sheet.name} 缺少必填字段映射，已跳过。`)
        continue
      }
      const source = { fileName: workbook.fileName, sheetName: sheet.name }

      if (assignment.role === 'income_detail') {
        incomeRows.push(...normalizeIncomeRows(sheet, asIncomeMapping(assignment), source))
      }
      if (assignment.role === 'ad_cost') {
        costRows.push(...normalizeCostRows(sheet, asCostMapping(assignment), source))
      }
      if (assignment.role === 'server_fee') {
        serverFeeRows.push(...normalizeCostRows(sheet, asCostMapping(assignment), source))
      }
      if (assignment.role === 'settlement') {
        settlementRows.push(...normalizeSettlementRows(sheet, asSettlementMapping(assignment), source))
      }
    }

    return {
      messages: localMessages,
      data: {
        sourceRows,
        incomeRows,
        costRows,
        serverFeeRows,
        settlementRows,
        includeServerFee: serverFeeRows.length > 0,
        toleranceCents: 0,
      },
    }
  }

  return (
    <main className="app-shell">
      <section className="top-band">
        <div>
          <p className="eyebrow">Local Excel Reconciliation</p>
          <h1>财务表校验工具</h1>
          <p className="lede">上传本地 Excel，映射多文件多 sheet，复核截图 OCR，再按月重算收入、买量成本和分成结算。</p>
        </div>
        <div className="status-strip" aria-label="校验概况">
          <Metric label="文件" value={workbooks.length} />
          <Metric label="映射" value={assignments.length} />
          <Metric label="OCR确认" value={confirmedOcrCount} />
          <Metric label="差异" value={issueCount} tone={issueCount > 0 ? 'bad' : 'good'} />
        </div>
      </section>

      <nav className="step-rail" aria-label="流程步骤">
        {stepLabels.map((label, index) => (
          <span key={label} className="step-pill">
            <span>{index + 1}</span>
            {label}
          </span>
        ))}
      </nav>

      {messages.length > 0 && (
        <section className="message-band" aria-live="polite">
          <AlertTriangle size={18} />
          <div>
            {messages.map((message) => (
              <p key={message}>{message}</p>
            ))}
          </div>
        </section>
      )}

      <section className="workspace-grid">
        <div className="panel upload-panel">
          <PanelTitle icon={Upload} title="上传Excel" action={isParsing ? '解析中...' : '本地文件'} />
          <label className="dropzone">
            <input
              type="file"
              multiple
              accept=".xlsx,.xls,.xlsm"
              onChange={(event) => void handleFiles(event.currentTarget.files)}
            />
            <Upload size={28} />
            <span>选择或拖入 xlsx/xls 文件</span>
            <small>腾讯文档请先下载为 Excel 再导入。</small>
          </label>
          <div className="file-list">
            {workbooks.map((workbook) => (
              <div className="file-row" key={workbook.id}>
                <FileSpreadsheet size={18} />
                <div>
                  <strong>{workbook.fileName}</strong>
                  <span>
                    {workbook.sheets.length} sheet /{' '}
                    {workbook.sheets.reduce((sum, sheet) => sum + sheet.images.length, 0)} 张图
                  </span>
                </div>
              </div>
            ))}
          </div>
        </div>

        <div className="panel mapping-panel">
          <PanelTitle icon={Table2} title="Sheet映射" action={`${assignments.length} 项`} />
          <div className="role-actions">
            {roleOrder.map((role) => {
              const Icon = roleMeta[role].icon
              return (
                <button className="icon-button text-button" key={role} onClick={() => addAssignment(role)} type="button">
                  <Icon size={16} />
                  {roleMeta[role].title}
                </button>
              )
            })}
          </div>
          <div className="mapping-list">
            {assignments.map((assignment) => (
              <MappingEditor
                key={assignment.id}
                assignment={assignment}
                workbooks={workbooks}
                onChange={(patch) => updateAssignment(assignment.id, patch)}
                onRemove={() => removeAssignment(assignment.id)}
              />
            ))}
          </div>
        </div>
      </section>

      <section className="panel ocr-panel">
        <PanelTitle icon={WandSparkles} title="OCR复核" action={`${selectedImages.length} 张截图`} />
        <div className="ocr-layout">
          <div className="image-grid">
            {selectedImages.map((image) => (
              <figure key={image.id} className="image-tile">
                <img src={image.dataUrl} alt={`${image.sheetName} ${image.name}`} />
                <figcaption>
                  <span>{image.sheetName}</span>
                  <button
                    className="icon-button"
                    disabled={ocrBusyId === image.id}
                    onClick={() => void runOcr(image)}
                    title="OCR识别"
                    type="button"
                  >
                    <WandSparkles size={16} />
                  </button>
                </figcaption>
              </figure>
            ))}
          </div>
          <div className="ocr-table-wrap">
            <div className="table-toolbar">
              <strong>确认后参与截图源数据校验</strong>
              <button className="icon-button text-button" onClick={addManualOcrRow} type="button">
                <Plus size={16} />
                新增手工行
              </button>
            </div>
            <table className="data-table compact-table">
              <thead>
                <tr>
                  <th>确认</th>
                  <th>游戏</th>
                  <th>渠道</th>
                  <th>月份</th>
                  <th>流水</th>
                  <th>账上收入</th>
                  <th>手续费</th>
                  <th>比例</th>
                  <th>分成收入</th>
                </tr>
              </thead>
              <tbody>
                {ocrRows.map((row) => (
                  <tr key={row.id}>
                    <td>
                      <input
                        checked={row.confirmed}
                        onChange={(event) => updateOcrRow(row.id, { confirmed: event.currentTarget.checked })}
                        type="checkbox"
                      />
                    </td>
                    {(['game', 'channel', 'month', 'gross', 'bookedIncome', 'fee', 'shareRatio', 'shareIncome'] as const).map(
                      (field) => (
                        <td key={field}>
                          <input
                            value={row[field]}
                            onChange={(event) => updateOcrRow(row.id, { [field]: event.currentTarget.value })}
                          />
                        </td>
                      ),
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </section>

      <section className="panel result-panel">
        <PanelTitle icon={PlayCircle} title="运行校验" action="0元容忍差异" />
        <div className="result-actions">
          <button className="primary-button" onClick={runValidation} type="button">
            <PlayCircle size={18} />
            运行校验
          </button>
          <button className="secondary-button" disabled={!result} onClick={() => void exportReport()} type="button">
            <Download size={18} />
            导出Excel报告
          </button>
        </div>
        {result && (
          <div className="result-body">
            <div className={`status-card ${result.status}`}>
              {result.status === 'pass' ? <CheckCircle2 size={24} /> : <AlertTriangle size={24} />}
              <div>
                <strong>{result.status === 'pass' ? '校验通过' : '发现差异'}</strong>
                <span>{result.issues.length} 条差异，{result.monthSummaries.length} 个结算月份</span>
              </div>
            </div>
            <table className="data-table">
              <thead>
                <tr>
                  <th>阶段</th>
                  <th>月份</th>
                  <th>字段</th>
                  <th>期望值</th>
                  <th>实际值</th>
                  <th>差异</th>
                  <th>说明</th>
                </tr>
              </thead>
              <tbody>
                {result.issues.map((issue) => (
                  <tr key={issue.id}>
                    <td>{issue.stage}</td>
                    <td>{issue.month ?? ''}</td>
                    <td>{issue.field}</td>
                    <td>{issue.expectedCents ?? issue.expected ?? ''}</td>
                    <td>{issue.actualCents ?? issue.actual ?? ''}</td>
                    <td>{issue.diffCents ?? ''}</td>
                    <td>{issue.message}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      <section className="panel manual-panel">
        <PanelTitle icon={BookOpen} title="使用手册" action="v1 本地Excel流程" />
        <div className="manual-grid">
          {manualSections.map((section, index) => (
            <article className="manual-card" key={section.title}>
              <span className="manual-index">{index + 1}</span>
              <h3>{section.title}</h3>
              <ul>
                {section.items.map((item) => (
                  <li key={item}>{item}</li>
                ))}
              </ul>
            </article>
          ))}
        </div>
        <div className="manual-note">
          <strong>差异处理顺序</strong>
          <p>
            先修正 OCR 确认数据和收入明细的差异，再处理收入明细汇总与最终结算单的差异。买量成本符号不确定时，优先回到映射区检查“符号模式”。
          </p>
        </div>
      </section>
    </main>
  )
}

function Metric({ label, value, tone }: { label: string; value: number; tone?: 'good' | 'bad' }) {
  return (
    <div className={`metric ${tone ?? ''}`}>
      <strong>{value}</strong>
      <span>{label}</span>
    </div>
  )
}

function PanelTitle({
  icon: Icon,
  title,
  action,
}: {
  icon: React.ComponentType<{ size?: number }>
  title: string
  action: string
}) {
  return (
    <header className="panel-title">
      <div>
        <Icon size={18} />
        <h2>{title}</h2>
      </div>
      <span>{action}</span>
    </header>
  )
}

function MappingEditor({
  assignment,
  workbooks,
  onChange,
  onRemove,
}: {
  assignment: RoleAssignment
  workbooks: ParsedWorkbook[]
  onChange: (patch: Partial<RoleAssignment>) => void
  onRemove: () => void
}) {
  const workbook = workbooks.find((item) => item.id === assignment.workbookId)
  const sheet = findSheet(workbooks, assignment)
  const headers = sheet ? getHeaderOptions(sheet, assignment.headerRowIndex) : []
  const fields = fieldLabels[assignment.role]
  const Icon = roleMeta[assignment.role].icon

  return (
    <section className="mapping-row">
      <div className="mapping-head">
        <Icon size={17} />
        <select value={assignment.role} onChange={(event) => onChange({ role: event.currentTarget.value as DataRole })}>
          {roleOrder.map((role) => (
            <option key={role} value={role}>
              {roleMeta[role].title}
            </option>
          ))}
        </select>
        <button className="icon-button" onClick={onRemove} title="删除映射" type="button">
          <Trash2 size={16} />
        </button>
      </div>
      <div className="mapping-controls">
        <label>
          文件
          <select
            value={assignment.workbookId}
            onChange={(event) => {
              const nextWorkbook = workbooks.find((item) => item.id === event.currentTarget.value)
              onChange({
                workbookId: event.currentTarget.value,
                sheetName: nextWorkbook?.sheets[0]?.name ?? '',
              })
            }}
          >
            {workbooks.map((item) => (
              <option key={item.id} value={item.id}>
                {item.fileName}
              </option>
            ))}
          </select>
        </label>
        <label>
          Sheet
          <select value={assignment.sheetName} onChange={(event) => onChange({ sheetName: event.currentTarget.value })}>
            {workbook?.sheets.map((item) => (
              <option key={item.name} value={item.name}>
                {item.name}
              </option>
            ))}
          </select>
        </label>
        {assignment.role !== 'source_screenshot' && (
          <label>
            表头行
            <input
              min={1}
              type="number"
              value={assignment.headerRowIndex + 1}
              onChange={(event) => onChange({ headerRowIndex: Math.max(0, Number(event.currentTarget.value) - 1) })}
            />
          </label>
        )}
        {(assignment.role === 'ad_cost' || assignment.role === 'server_fee') && (
          <label>
            符号模式
            <select value={assignment.signMode} onChange={(event) => onChange({ signMode: event.currentTarget.value as CostSignMode })}>
              <option value="as_is">使用原符号</option>
              <option value="invert">取反</option>
              <option value="positive_cost">按正成本</option>
            </select>
          </label>
        )}
      </div>
      {fields.length > 0 && (
        <div className="field-grid">
          {fields.map((field) => (
            <label key={field.key}>
              {field.label}
              {field.required && <sup>*</sup>}
              <select
                value={assignment.fields[field.key] ?? ''}
                onChange={(event) =>
                  onChange({
                    fields: {
                      ...assignment.fields,
                      [field.key]: event.currentTarget.value === '' ? undefined : Number(event.currentTarget.value),
                    },
                  })
                }
              >
                <option value="">未选择</option>
                {headers.map((header, index) => (
                  <option key={`${header}-${index}`} value={index}>
                    {index + 1}. {header}
                  </option>
                ))}
              </select>
            </label>
          ))}
        </div>
      )}
    </section>
  )
}

  function autoAssignmentsForWorkbook(workbook: ParsedWorkbook): RoleAssignment[] {
  return workbook.sheets.flatMap((sheet, index) => {
    const name = sheet.name
    if (name.includes('明细截图') || (sheet.images.length > 0 && name.includes('截图'))) {
      return [createAssignment('source_screenshot', workbook, sheet)]
    }
    if (name.includes('收入明细')) {
      return [createAssignment('income_detail', workbook, sheet)]
    }
    if (name.includes('广告金') || name.includes('买量')) {
      return [createAssignment('ad_cost', workbook, sheet)]
    }
    if (name.includes('服务器')) {
      return [createAssignment('server_fee', workbook, sheet)]
    }
    if (index === 0 || sheet.rows.some((row) => row.some((cell) => String(cell ?? '').includes('分成结算单')))) {
      return [createAssignment('settlement', workbook, sheet)]
    }
    return []
  })
}

function createAssignment(role: DataRole, workbook: ParsedWorkbook, sheet: SheetData): RoleAssignment {
  const headerRowIndex = role === 'source_screenshot' ? 0 : guessHeaderRowIndex(sheet)
  return {
    id: `${workbook.id}:${sheet.name}:${role}:${Date.now()}:${Math.random().toString(16).slice(2)}`,
    role,
    workbookId: workbook.id,
    sheetName: sheet.name,
    headerRowIndex,
    signMode: 'as_is',
    fields: guessFields(role, sheet, headerRowIndex),
  }
}

function guessFields(role: DataRole, sheet: SheetData, headerRowIndex: number): FieldMap {
  const headers = getHeaderOptions(sheet, headerRowIndex)
  const find = (...keywords: string[]) =>
    headers.findIndex((header) => keywords.every((keyword) => header.includes(keyword)))
  const first = (...matches: string[][]) => {
    for (const match of matches) {
      const index = find(...match)
      if (index >= 0) return index
    }
    return undefined
  }

  if (role === 'income_detail') {
    return {
      game: first(['游戏名称'], ['游戏']),
      channel: first(['渠道'], ['平台']),
      month: first(['账单月份'], ['月份']),
      gross: first(['流水']),
      bookedIncome: first(['账上收入'], ['不含税']),
      fee: first(['手续费']),
      shareRatio: first(['分成比例']),
      shareIncome: first(['分成收入'], ['含税']),
    }
  }
  if (role === 'ad_cost' || role === 'server_fee') {
    return {
      month: first(['月份'], ['账期']),
      game: first(['转出游戏'], ['游戏名称'], ['游戏']),
      channel: first(['类型'], ['渠道'], ['模式']),
      cost:
        role === 'server_fee'
          ? first(['服务器'], ['费用'], ['金额'])
          : first(['转出游戏应减少成本'], ['实际付款金额'], ['买量成本'], ['成本'], ['信息服务费']),
    }
  }
  if (role === 'settlement') {
    return {
      month: first(['月份'], ['计费周期']),
      gross: first(['流水'], ['总流水']),
      income: first(['收入']),
      adCost: first(['买量成本']),
      netProfit: first(['净利润']),
      shareRatio: first(['分成比例']),
      shareAmount: first(['分成金额']),
      serverFee: first(['服务器']),
      partnerSettlement: first(['结算分成金额'], ['和爱谱雷']),
      priorSettled: first(['往期']),
      currentSettlement: first(['本期']),
    }
  }
  return {}
}

function findSheet(workbooks: ParsedWorkbook[], assignment: Pick<RoleAssignment, 'workbookId' | 'sheetName'>) {
  return workbooks
    .find((workbook) => workbook.id === assignment.workbookId)
    ?.sheets.find((sheet) => sheet.name === assignment.sheetName)
}

function hasRequiredFields(assignment: RoleAssignment): boolean {
  return fieldLabels[assignment.role]
    .filter((field) => field.required)
    .every((field) => assignment.fields[field.key] !== undefined)
}

function asIncomeMapping(assignment: RoleAssignment): IncomeMapping {
  return {
    headerRowIndex: assignment.headerRowIndex,
    fields: assignment.fields as IncomeMapping['fields'],
  }
}

function asCostMapping(assignment: RoleAssignment): CostMapping {
  return {
    headerRowIndex: assignment.headerRowIndex,
    signMode: assignment.signMode,
    fields: assignment.fields as CostMapping['fields'],
  }
}

function asSettlementMapping(assignment: RoleAssignment): SettlementMapping {
  return {
    headerRowIndex: assignment.headerRowIndex,
    fields: assignment.fields as SettlementMapping['fields'],
  }
}

export default App
