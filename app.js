const STORAGE_KEY = "physics-lab-workbench-v1"
const SQRT3 = Math.sqrt(3)
const PLOT_DIMENSION = {
  width: 960,
  height: 540,
  margin: { top: 44, right: 32, bottom: 74, left: 84 },
}
const CRC32_TABLE = createCrc32Table()
const DOCX_CONTENT_WIDTH_DXA = 9026
const DOCX_EMU_PER_PX = 9525
const DOCX_MAX_IMAGE_WIDTH_PX = 640
const WORD_ML_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
const DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
const DRAWING_MAIN_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
const DOC_BLOCK_TOKEN_INFO = {
  "table.data": "插入当前原始数据表。",
  "table.summary": "插入当前统计汇总表。",
  "plot.current": "插入当前绘图。",
  "plot.equation": "当前绘图拟合方程。",
  "plot.r2": "当前绘图相关系数 R²。",
  "plot.label": "当前绘图模型名称。",
  "plot.points": "当前绘图散点数量。",
  "plot.x_label": "当前绘图横轴标题。",
  "plot.y_label": "当前绘图纵轴标题。",
  "plot.x_min": "当前绘图横轴最小值。",
  "plot.x_max": "当前绘图横轴最大值。",
  "plot.y_min": "当前绘图纵轴最小值。",
  "plot.y_max": "当前绘图纵轴最大值。",
}

const CONSTANTS = [
  { symbol: "g", label: "重力加速度", value: "9.80665", unit: "m/s^2" },
  { symbol: "c", label: "真空光速", value: "299792458", unit: "m/s" },
  { symbol: "k", label: "玻尔兹曼常数", value: "1.380649e-23", unit: "J/K" },
  { symbol: "h", label: "普朗克常数", value: "6.62607015e-34", unit: "J·s" },
  { symbol: "e", label: "元电荷", value: "1.602176634e-19", unit: "C" },
  { symbol: "N_A", label: "阿伏伽德罗常数", value: "6.02214076e23", unit: "mol^-1" },
]

const dom = {
  constantsPalette: document.getElementById("constants-palette"),
  activeCellLabel: document.getElementById("active-cell-label"),
  autosaveState: document.getElementById("autosave-state"),
  dataTable: document.getElementById("data-table"),
  columnSummary: document.getElementById("column-summary"),
  roundingValue: document.getElementById("rounding-value"),
  roundingUncertainty: document.getElementById("rounding-uncertainty"),
  roundingDigits: document.getElementById("rounding-digits"),
  roundedUncertainty: document.getElementById("rounded-uncertainty"),
  roundedValue: document.getElementById("rounded-value"),
  roundedFinal: document.getElementById("rounded-final"),
  roundingFormula: document.getElementById("rounding-formula"),
  plotControls: document.getElementById("plot-controls"),
  fitSummary: document.getElementById("fit-summary"),
  plotStatus: document.getElementById("plot-status"),
  plotStage: document.getElementById("plot-stage"),
  docInput: document.getElementById("doc-input"),
  tokenList: document.getElementById("token-list"),
  docPreview: document.getElementById("doc-preview"),
  projectFile: document.getElementById("project-file"),
  templateFile: document.getElementById("template-file"),
}

const runtime = {
  activeCell: null,
  lastComputed: null,
  lastPlotSvg: "",
  lastPlotContext: null,
  lastPlotMeta: null,
  dragging: null,
  aliasDrafts: {},
  mathTypesetTimer: null,
  docPreviewSyncTimer: null,
  docxTemplate: null,
  ommlCache: new Map(),
}

let state = normalizeState(loadFromStorage() || createSampleState())

init()

function init() {
  renderConstants()
  bindEvents()
  refresh({ renderTable: true, renderPlotControls: true, syncInputs: true })
}

function createBlankState() {
  return {
    title: "未命名实验",
    columns: [
      createColumnConfig(0, { name: "测量量 X", alias: "x", unit: "" }),
      createColumnConfig(1, { name: "测量量 Y", alias: "y", unit: "" }),
    ],
    rows: Array.from({ length: 6 }, () => ["", ""]),
    plot: {
      xCol: "0",
      yCol: "1",
      xError: "",
      yError: "",
      fit: "linear",
      degree: 2,
      xLabel: "测量量 X",
      yLabel: "测量量 Y",
      legend: true,
      view: null,
    },
    rounding: {
      value: "",
      uncertainty: "",
      digits: "1",
    },
    document: {
      assets: [],
      text: [
        "# 实验报告",
        "",
        "## 数据结果",
        "",
        "- 横轴平均值：{{x.mean}}",
        "- 纵轴最终结果：{{y.result}}",
        "",
        "## 公式区",
        "",
        "$$y = kx + b$$",
        "",
        "这里继续补写实验原理、步骤、误差分析与结论。",
      ].join("\n"),
    },
  }
}

function createSampleState() {
  return {
    title: "欧姆定律实验",
    columns: [
      createColumnConfig(0, { name: "电压 U", alias: "voltage", unit: "V", resolution: "0.01" }),
      createColumnConfig(1, { name: "电流 I", alias: "current", unit: "A", resolution: "0.001" }),
      createColumnConfig(2, { name: "电流不确定度", alias: "current_err", unit: "A", resolution: "0" }),
    ],
    rows: [
      ["1.0", "0.102", "0.003"],
      ["2.0", "0.203", "0.003"],
      ["3.0", "0.303", "0.004"],
      ["4.0", "0.406", "0.004"],
      ["5.0", "0.504", "0.004"],
      ["6.0", "0.607", "0.005"],
    ],
    plot: {
      xCol: "0",
      yCol: "1",
      xError: "",
      yError: "2",
      fit: "linear",
      degree: 2,
      xLabel: "电压 U",
      yLabel: "电流 I",
      legend: true,
      view: null,
    },
    rounding: {
      value: "12.3478",
      uncertainty: "0.0412",
      digits: "1",
    },
    document: {
      assets: [],
      text: [
        "# 欧姆定律实验报告",
        "",
        "## 自动结果",
        "",
        "- 电压平均值：{{voltage.mean}} {{voltage.unit}}",
        "- 电流合成不确定度：{{current.combined}} {{current.unit}}",
        "- 电流最终结果：{{current.result}} {{current.unit}}",
        "",
        "## 拟合表达式",
        "",
        "$$I = \\frac{1}{R}U + b$$",
        "",
        "本地软件会实时替换变量，因此报告里可以直接引用统计结果。",
      ].join("\n"),
    },
  }
}

function createColumnConfig(index, overrides = {}) {
  return {
    name: overrides.name || `数据列 ${index + 1}`,
    alias: overrides.alias || `col${index + 1}`,
    unit: overrides.unit || "",
    resolution: overrides.resolution ?? "0.01",
    divisor: overrides.divisor ?? String(SQRT3),
    coverage: overrides.coverage ?? "2",
    uncDigits: overrides.uncDigits ?? "1",
  }
}

function normalizeState(raw) {
  const fallback = createSampleState()
  const columnsInput = Array.isArray(raw?.columns) && raw.columns.length ? raw.columns : fallback.columns
  const columns = columnsInput.map((column, index) => ({
    ...createColumnConfig(index),
    ...column,
    alias: sanitizeAlias(column?.alias || `col${index + 1}`, index),
    uncDigits: String(column?.uncDigits ?? "1") === "2" ? "2" : "1",
  }))

  const rowsInput = Array.isArray(raw?.rows) && raw.rows.length
    ? raw.rows
    : fallback.rows

  const rows = rowsInput.map((row) => {
    const normalized = Array.isArray(row) ? row.map((cell) => cell == null ? "" : String(cell)) : []
    while (normalized.length < columns.length) normalized.push("")
    return normalized.slice(0, columns.length)
  })

  while (rows.length < 3) {
    rows.push(Array.from({ length: columns.length }, () => ""))
  }

  const plot = {
    xCol: isValidColumnSelection(raw?.plot?.xCol, columns.length) ? String(raw.plot.xCol) : "0",
    yCol: isValidColumnSelection(raw?.plot?.yCol, columns.length) ? String(raw.plot.yCol) : String(Math.min(1, columns.length - 1)),
    xError: normalizeErrorSource(raw?.plot?.xError, columns.length),
    yError: normalizeErrorSource(raw?.plot?.yError, columns.length),
    fit: ["none", "linear", "polynomial", "log"].includes(raw?.plot?.fit) ? raw.plot.fit : fallback.plot.fit,
    degree: clampInteger(raw?.plot?.degree, 2, 6, 2),
    xLabel: String(raw?.plot?.xLabel ?? columns[0]?.name ?? "X"),
    yLabel: String(raw?.plot?.yLabel ?? columns[1]?.name ?? "Y"),
    legend: raw?.plot?.legend !== false,
    view: isValidPlotView(raw?.plot?.view) ? raw.plot.view : null,
  }

  return {
    title: String(raw?.title || fallback.title),
    columns,
    rows,
    plot,
    rounding: {
      value: raw?.rounding?.value == null ? fallback.rounding.value : String(raw.rounding.value),
      uncertainty: raw?.rounding?.uncertainty == null ? fallback.rounding.uncertainty : String(raw.rounding.uncertainty),
      digits: String(raw?.rounding?.digits ?? fallback.rounding.digits) === "2" ? "2" : "1",
    },
    document: {
      assets: normalizeDocumentAssets(raw?.document?.assets),
      text: String(raw?.document?.text ?? fallback.document.text),
    },
  }
}

function normalizeDocumentAssets(rawAssets) {
  if (!Array.isArray(rawAssets)) return []

  return rawAssets
    .map((asset, index) => normalizeDocumentAsset(asset, index))
    .filter(Boolean)
}

function normalizeDocumentAsset(rawAsset, index) {
  const type = rawAsset?.type === "plot" ? "plot" : "table"

  if (type === "plot") {
    return {
      type: "plot",
      token: normalizeDocumentAssetToken(rawAsset?.token, `plot.saved_${index + 1}`),
      title: String(rawAsset?.title || `绘图快照 ${index + 1}`),
      svg: String(rawAsset?.svg || ""),
      meta: normalizePlotMeta(rawAsset?.meta),
    }
  }

  const kind = rawAsset?.kind === "summary" ? "summary" : "data"
  const fallbackToken = kind === "summary" ? `table.summary_${index + 1}` : `table.data_${index + 1}`
  return {
    type: "table",
    kind,
    token: normalizeDocumentAssetToken(rawAsset?.token, fallbackToken),
    title: String(rawAsset?.title || (kind === "summary" ? `统计表快照 ${index + 1}` : `数据表快照 ${index + 1}`)),
    markdown: String(rawAsset?.markdown || ""),
  }
}

function normalizeDocumentAssetToken(value, fallback) {
  const normalized = String(value || "")
    .trim()
    .replace(/[^\w.\u4e00-\u9fa5]+/g, "_")
    .replace(/^_+|_+$/g, "")
  return normalized || fallback
}

function bindEvents() {
  document.addEventListener("click", handleActionClick)
  dom.projectFile.addEventListener("change", handleProjectImport)
  dom.templateFile.addEventListener("change", handleTemplateImport)

  dom.dataTable.addEventListener("focusin", handleTableFocus)
  dom.dataTable.addEventListener("input", handleTableInput)

  dom.columnSummary.addEventListener("input", handleSummaryInput)
  dom.columnSummary.addEventListener("change", handleSummaryInput)

  dom.roundingValue.addEventListener("input", () => {
    state.rounding.value = dom.roundingValue.value
    renderRounding()
    persistState()
  })
  dom.roundingUncertainty.addEventListener("input", () => {
    state.rounding.uncertainty = dom.roundingUncertainty.value
    renderRounding()
    persistState()
  })
  dom.roundingDigits.addEventListener("change", () => {
    state.rounding.digits = dom.roundingDigits.value
    renderRounding()
    persistState()
  })

  dom.plotControls.addEventListener("input", handlePlotControlChange)
  dom.plotControls.addEventListener("change", handlePlotControlChange)

  dom.docInput.addEventListener("input", () => {
    state.document.text = dom.docInput.value
    renderDocument(runtime.lastComputed, false)
    persistState()
  })

  dom.plotStage.addEventListener("wheel", handlePlotWheel, { passive: false })
  dom.plotStage.addEventListener("mousedown", handlePlotMouseDown)
  window.addEventListener("mousemove", handleWindowMouseMove)
  window.addEventListener("mouseup", handleWindowMouseUp)
}

function refresh({ renderTable = false, renderPlotControls = false, syncInputs = false } = {}) {
  const computed = computeAll()
  runtime.lastComputed = computed

  if (renderTable) {
    renderTableView(computed)
  } else {
    applyTableWarnings(computed)
    syncHeaderAliases()
    updateActiveCellIndicator()
  }

  renderColumnSummary(computed)

  if (renderPlotControls) {
    renderPlotControlPanel()
  }

  renderRounding(syncInputs)
  renderPlot(computed)
  renderDocument(computed, syncInputs)
  persistState()
}

function computeAll() {
  const columns = state.columns.map((column, index) => computeColumnStats(column, index))
  return {
    columns,
  }
}

function computeColumnStats(column, index) {
  const numericRows = []
  const cellWarnings = new Set()
  let invalidCount = 0

  state.rows.forEach((row, rowIndex) => {
    const raw = String(row[index] ?? "").trim()
    if (!raw) {
      return
    }

    const numeric = parseNumeric(raw)
    if (numeric == null) {
      invalidCount += 1
      cellWarnings.add(rowIndex)
      return
    }

    numericRows.push({ rowIndex, value: numeric, raw })
  })

  const decimalPlacesList = numericRows
    .map((entry) => countDecimalPlaces(entry.raw))
    .filter((value) => value != null)

  const modalDecimals = getMode(decimalPlacesList)
  let decimalMismatchCount = 0
  let significantOverflowCount = 0

  numericRows.forEach((entry) => {
    const decimals = countDecimalPlaces(entry.raw)
    const significantDigits = countSignificantDigits(entry.raw)

    if (modalDecimals != null && decimals != null && decimals !== modalDecimals) {
      decimalMismatchCount += 1
      cellWarnings.add(entry.rowIndex)
    }

    if (significantDigits != null && significantDigits > 8) {
      significantOverflowCount += 1
      cellWarnings.add(entry.rowIndex)
    }
  })

  const values = numericRows.map((entry) => entry.value)
  const count = values.length
  const mean = count ? values.reduce((sum, value) => sum + value, 0) / count : NaN
  const stdDev = count > 1 ? sampleStdDev(values) : 0
  const uncertaintyA = count ? stdDev / Math.sqrt(count) : 0
  const resolution = Math.abs(parseNumeric(column.resolution) ?? 0)
  const divisor = Math.abs(parseNumeric(column.divisor) ?? SQRT3) || SQRT3
  const coverage = Math.abs(parseNumeric(column.coverage) ?? 2) || 2
  const uncertaintyB = resolution ? resolution / divisor : 0
  const combined = Math.sqrt((uncertaintyA || 0) ** 2 + (uncertaintyB || 0) ** 2)
  const extended = combined * coverage
  const rounded = formatMeasurementResult(mean, combined, Number(column.uncDigits || 1))

  const warnings = []
  if (invalidCount) warnings.push(`发现 ${invalidCount} 个非数值单元，已跳过统计。`)
  if (decimalMismatchCount) warnings.push(`发现 ${decimalMismatchCount} 个小数位与本列主流格式不一致。`)
  if (significantOverflowCount) warnings.push(`发现 ${significantOverflowCount} 个数字有效位数偏多。`)

  return {
    index,
    name: column.name || `数据列 ${index + 1}`,
    alias: sanitizeAlias(column.alias || `col${index + 1}`, index),
    unit: column.unit || "",
    resolution,
    divisor,
    coverage,
    uncDigits: Number(column.uncDigits || 1) === 2 ? 2 : 1,
    count,
    mean,
    stdDev,
    uncertaintyA,
    uncertaintyB,
    combined,
    extended,
    rounded,
    residuals: numericRows.map((entry) => ({
      rowIndex: entry.rowIndex,
      value: entry.value - mean,
    })),
    warnings,
    cellWarnings,
  }
}

function renderConstants() {
  dom.constantsPalette.innerHTML = CONSTANTS.map((constant) => `
    <button type="button" class="constant-button" data-action="insert-constant" data-value="${escapeAttribute(constant.value)}">
      <strong>${escapeHtml(constant.symbol)} = ${escapeHtml(constant.value)}</strong>
      <span>${escapeHtml(constant.label)}</span>
      <small>${escapeHtml(constant.unit)}</small>
    </button>
  `).join("")
}

function renderTableView(computed) {
  const rowsHtml = state.rows.map((row, rowIndex) => {
    const cells = state.columns.map((column, columnIndex) => {
      const warning = computed.columns[columnIndex]?.cellWarnings.has(rowIndex) ? "warning" : ""
      const active = runtime.activeCell?.row === rowIndex && runtime.activeCell?.col === columnIndex ? "active" : ""
      return `
        <td>
          <input
            class="cell-input ${warning} ${active}"
            data-row="${rowIndex}"
            data-col="${columnIndex}"
            value="${escapeAttribute(row[columnIndex] || "")}"
            placeholder="输入测量值"
          >
        </td>
      `
    }).join("")

    return `
      <tr>
        <td class="row-index">
          <div>${rowIndex + 1}</div>
          <button type="button" class="tiny-button ghost" data-action="remove-row" data-row="${rowIndex}" ${state.rows.length <= 1 ? "disabled" : ""}>
            删行
          </button>
        </td>
        ${cells}
      </tr>
    `
  }).join("")

  const headersHtml = state.columns.map((column, index) => `
    <th class="header-cell">
      <div class="header-stack">
        <label>
          列名
          <input class="header-input" data-col="${index}" value="${escapeAttribute(column.name)}">
        </label>
        <label>
          单位
          <input class="unit-input" data-col="${index}" value="${escapeAttribute(column.unit || "")}">
        </label>
        <div class="header-meta">
          <span><code>${escapeHtml(column.alias || `col${index + 1}`)}</code></span>
          <button type="button" class="tiny-button ghost" data-action="remove-column" data-col="${index}" ${state.columns.length <= 1 ? "disabled" : ""}>
            删列
          </button>
        </div>
      </div>
    </th>
  `).join("")

  dom.dataTable.innerHTML = `
    <thead>
      <tr>
        <th class="row-index">#</th>
        ${headersHtml}
      </tr>
    </thead>
    <tbody>${rowsHtml}</tbody>
  `

  updateActiveCellIndicator()
}

function applyTableWarnings(computed) {
  dom.dataTable.querySelectorAll(".cell-input").forEach((input) => {
    const row = Number(input.dataset.row)
    const col = Number(input.dataset.col)
    const warning = computed.columns[col]?.cellWarnings.has(row)
    const active = runtime.activeCell?.row === row && runtime.activeCell?.col === col
    input.classList.toggle("warning", Boolean(warning))
    input.classList.toggle("active", Boolean(active))
  })
}

function renderColumnSummary(computed) {
  dom.columnSummary.innerHTML = computed.columns.map((stats) => {
    const residuals = stats.residuals.slice(0, 5).map((item) => `
      <span class="pill">r${item.rowIndex + 1} = ${formatAuto(item.value)}</span>
    `).join("")

    const warnings = stats.warnings.length
      ? stats.warnings.map((warning) => `<span class="pill warning">${escapeHtml(warning)}</span>`).join("")
      : `<span class="pill">有效数字检查通过</span>`

    return `
      <article class="summary-card">
        <h3>${escapeHtml(stats.name)}</h3>
        <div class="muted">变量别名：<code>${escapeHtml(stats.alias)}</code>，可在文档中使用 <code>{{${escapeHtml(stats.alias)}.result}}</code></div>

        <div class="config-grid">
          <label>
            变量别名
            <input class="summary-config" data-col="${stats.index}" data-key="alias" value="${escapeAttribute(getAliasInputValue(stats.index, stats.alias))}" placeholder="例如 voltage / mass / table_1">
          </label>
          <label>
            仪器分辨率
            <input class="summary-config" data-col="${stats.index}" data-key="resolution" value="${escapeAttribute(state.columns[stats.index].resolution)}">
          </label>
          <label>
            B 类分母
            <input class="summary-config" data-col="${stats.index}" data-key="divisor" value="${escapeAttribute(state.columns[stats.index].divisor)}">
          </label>
          <label>
            覆盖因子 k
            <input class="summary-config" data-col="${stats.index}" data-key="coverage" value="${escapeAttribute(state.columns[stats.index].coverage)}">
          </label>
          <label>
            不确定度有效数字
            <select class="summary-config" data-col="${stats.index}" data-key="uncDigits">
              <option value="1" ${stats.uncDigits === 1 ? "selected" : ""}>1 位</option>
              <option value="2" ${stats.uncDigits === 2 ? "selected" : ""}>2 位</option>
            </select>
          </label>
        </div>

        <div class="stat-grid">
          <article class="stat-card">
            <span>样本数 n</span>
            <strong>${stats.count || 0}</strong>
          </article>
          <article class="stat-card">
            <span>算术平均值</span>
            <strong>${formatAuto(stats.mean)}</strong>
          </article>
          <article class="stat-card">
            <span>标准偏差 s</span>
            <strong>${formatAuto(stats.stdDev)}</strong>
          </article>
          <article class="stat-card">
            <span>A 类不确定度</span>
            <strong>${formatAuto(stats.uncertaintyA)}</strong>
          </article>
          <article class="stat-card">
            <span>B 类不确定度</span>
            <strong>${formatAuto(stats.uncertaintyB)}</strong>
          </article>
          <article class="stat-card">
            <span>合成不确定度</span>
            <strong>${formatAuto(stats.combined)}</strong>
          </article>
          <article class="stat-card accent">
            <span>位对齐结果</span>
            <strong>${escapeHtml(stats.rounded.expression)}</strong>
          </article>
        </div>

        <div class="warning-list">${warnings}</div>
        <div class="residual-list">${residuals || '<span class="pill">暂无残差</span>'}</div>
      </article>
    `
  }).join("")
}

function renderRounding(syncInputs = false) {
  if (syncInputs) {
    dom.roundingValue.value = state.rounding.value
    dom.roundingUncertainty.value = state.rounding.uncertainty
    dom.roundingDigits.value = state.rounding.digits
  }

  const value = parseNumeric(state.rounding.value)
  const uncertainty = parseNumeric(state.rounding.uncertainty)
  const digits = Number(state.rounding.digits) === 2 ? 2 : 1

  if (value == null || uncertainty == null || uncertainty < 0) {
    dom.roundedUncertainty.textContent = "-"
    dom.roundedValue.textContent = "-"
    dom.roundedFinal.textContent = "-"
    dom.roundingFormula.textContent = "输入测量值与不确定度后，会自动执行“只进不舍”和“四舍六入五凑偶”，并给出位对齐说明。"
    return
  }

  const rounded = formatMeasurementResult(value, uncertainty, digits)
  dom.roundedUncertainty.textContent = rounded.uncertaintyText
  dom.roundedValue.textContent = rounded.valueText
  dom.roundedFinal.textContent = rounded.expression
  dom.roundingFormula.textContent = rounded.formula
}

function renderPlotControlPanel() {
  const columnOptions = state.columns.map((column, index) => `
    <option value="${index}" ${String(index) === state.plot.xCol ? "selected" : ""}>
      ${escapeHtml(column.name)}
    </option>
  `).join("")

  const yOptions = state.columns.map((column, index) => `
    <option value="${index}" ${String(index) === state.plot.yCol ? "selected" : ""}>
      ${escapeHtml(column.name)}
    </option>
  `).join("")

  const errorOptions = `
    <option value="">无</option>
    ${state.columns.map((column, index) => `
      <option value="${index}" ${String(index) === state.plot.xError ? "selected" : ""}>
        列数据：${escapeHtml(column.name)}
      </option>
    `).join("")}
    ${state.columns.map((column, index) => `
      <option value="combined:${index}" ${`combined:${index}` === state.plot.xError ? "selected" : ""}>
        合成不确定度：${escapeHtml(column.name)}
      </option>
    `).join("")}
  `

  const errorOptionsY = `
    <option value="">无</option>
    ${state.columns.map((column, index) => `
      <option value="${index}" ${String(index) === state.plot.yError ? "selected" : ""}>
        列数据：${escapeHtml(column.name)}
      </option>
    `).join("")}
    ${state.columns.map((column, index) => `
      <option value="combined:${index}" ${`combined:${index}` === state.plot.yError ? "selected" : ""}>
        合成不确定度：${escapeHtml(column.name)}
      </option>
    `).join("")}
  `

  dom.plotControls.innerHTML = `
    <label>
      横轴列
      <select data-plot-key="xCol">${columnOptions}</select>
    </label>
    <label>
      纵轴列
      <select data-plot-key="yCol">${yOptions}</select>
    </label>
    <label>
      横轴误差
      <select data-plot-key="xError">${errorOptions}</select>
    </label>
    <label>
      纵轴误差
      <select data-plot-key="yError">${errorOptionsY}</select>
    </label>
    <label>
      拟合类型
      <select data-plot-key="fit">
        <option value="none" ${state.plot.fit === "none" ? "selected" : ""}>仅散点</option>
        <option value="linear" ${state.plot.fit === "linear" ? "selected" : ""}>线性拟合</option>
        <option value="polynomial" ${state.plot.fit === "polynomial" ? "selected" : ""}>多项式拟合</option>
        <option value="log" ${state.plot.fit === "log" ? "selected" : ""}>对数拟合</option>
      </select>
    </label>
    <label>
      多项式阶数
      <input data-plot-key="degree" type="number" min="2" max="6" value="${state.plot.degree}" ${state.plot.fit === "polynomial" ? "" : "disabled"}>
    </label>
    <label>
      横轴名称
      <input data-plot-key="xLabel" value="${escapeAttribute(state.plot.xLabel)}">
    </label>
    <label>
      纵轴名称
      <input data-plot-key="yLabel" value="${escapeAttribute(state.plot.yLabel)}">
    </label>
    <label>
      图例显示
      <select data-plot-key="legend">
        <option value="true" ${state.plot.legend ? "selected" : ""}>显示</option>
        <option value="false" ${!state.plot.legend ? "selected" : ""}>隐藏</option>
      </select>
    </label>
  `
}

function renderPlot(computed) {
  const plotData = collectPlotData(computed)
  runtime.lastPlotContext = null
  runtime.lastPlotSvg = ""
  runtime.lastPlotMeta = buildPlotMeta({
    label: "数据不足",
    equation: "当前无法给出拟合表达式。",
    r2: null,
    pointCount: plotData.points.length,
    view: null,
  })

  if (plotData.points.length < 2) {
    dom.fitSummary.innerHTML = `
      <article class="stat-card">
        <span>状态</span>
        <strong>数据不足</strong>
      </article>
    `
    dom.plotStage.innerHTML = `
      <div class="empty-state">
        <div>
          <strong>至少需要 2 个有效散点</strong>
          <p>请检查横轴、纵轴列选择和数据录入格式。</p>
        </div>
      </div>
    `
    dom.plotStatus.textContent = "当前无法绘图：有效散点不足 2 个。"
    return
  }

  const fit = calculateFit(plotData.points, state.plot.fit, state.plot.degree)
  const domain = buildDataDomain(plotData.points)
  const view = normalizePlotView(state.plot.view, domain)
  state.plot.view = view

  const svg = buildPlotSvg(plotData, fit, view)
  runtime.lastPlotSvg = svg
  runtime.lastPlotContext = { view, domain, plotData }
  runtime.lastPlotMeta = buildPlotMeta({
    label: fit.label,
    equation: fit.equation,
    r2: fit.r2,
    pointCount: plotData.points.length,
    view,
  })

  dom.plotStage.innerHTML = svg
  dom.fitSummary.innerHTML = `
    <article class="stat-card">
      <span>散点数量</span>
      <strong>${plotData.points.length}</strong>
    </article>
    <article class="stat-card">
      <span>拟合模型</span>
      <strong>${escapeHtml(fit.label)}</strong>
    </article>
    <article class="stat-card">
      <span>拟合方程</span>
      <strong>${escapeHtml(fit.equation)}</strong>
    </article>
    <article class="stat-card accent">
      <span>相关系数 R²</span>
      <strong>${fit.r2 == null ? "-" : fit.r2.toFixed(5)}</strong>
    </article>
  `
  dom.plotStatus.textContent = `已绘制 ${plotData.points.length} 个散点。当前模型：${fit.label}。`
}

function renderDocument(computed, syncInputs = false) {
  if (syncInputs) {
    dom.docInput.value = state.document.text
  }

  const tokens = buildDocumentTokens(computed)
  const substituted = applyTemplateTokens(state.document.text, tokens)
  dom.tokenList.innerHTML = buildDocumentTokenList(tokens)
  dom.docPreview.innerHTML = renderMarkdown(substituted)
  scheduleMathTypeset()
}

function handleActionClick(event) {
  const button = event.target.closest("[data-action]")
  if (!button) return

  const action = button.dataset.action

  if (action === "add-row") {
    state.rows.push(Array.from({ length: state.columns.length }, () => ""))
    refresh({ renderTable: true, renderPlotControls: false, syncInputs: false })
    announce("已新增数据行。")
    return
  }

  if (action === "add-column") {
    addColumn()
    refresh({ renderTable: true, renderPlotControls: true, syncInputs: false })
    announce("已新增数据列。")
    return
  }

  if (action === "remove-row") {
    const rowIndex = Number(button.dataset.row)
    if (Number.isInteger(rowIndex) && state.rows.length > 1) {
      state.rows.splice(rowIndex, 1)
      if (runtime.activeCell?.row === rowIndex) runtime.activeCell = null
      else if (runtime.activeCell && runtime.activeCell.row > rowIndex) runtime.activeCell.row -= 1
      refresh({ renderTable: true, renderPlotControls: false, syncInputs: false })
      announce(`已删除第 ${rowIndex + 1} 行。`)
    }
    return
  }

  if (action === "remove-column") {
    const colIndex = Number(button.dataset.col)
    if (Number.isInteger(colIndex) && state.columns.length > 1) {
      removeColumn(colIndex)
      refresh({ renderTable: true, renderPlotControls: true, syncInputs: false })
      announce(`已删除第 ${colIndex + 1} 列。`)
    }
    return
  }

  if (action === "insert-constant") {
    const value = button.dataset.value || ""
    insertConstant(value)
    return
  }

  if (action === "insert-doc-snippet") {
    insertDocumentSnippet(button.dataset.snippet || "")
    return
  }

  if (action === "save-table-asset") {
    saveTableAsset(button.dataset.kind === "summary" ? "summary" : "data")
    return
  }

  if (action === "save-plot-asset") {
    savePlotAsset()
    return
  }

  if (action === "load-sample") {
    state = normalizeState(createSampleState())
    runtime.activeCell = null
    runtime.aliasDrafts = {}
    refresh({ renderTable: true, renderPlotControls: true, syncInputs: true })
    announce("已载入示例项目。")
    return
  }

  if (action === "reset-project") {
    state = normalizeState(createBlankState())
    runtime.activeCell = null
    runtime.aliasDrafts = {}
    refresh({ renderTable: true, renderPlotControls: true, syncInputs: true })
    announce("已恢复为空白项目。")
    return
  }

  if (action === "save-project") {
    downloadTextFile(`${safeFileName(state.title || "physics-workbench")}.json`, JSON.stringify(state, null, 2), "application/json")
    announce("项目 JSON 已导出。")
    return
  }

  if (action === "import-project") {
    dom.projectFile.click()
    return
  }

  if (action === "import-docx-template") {
    dom.templateFile.click()
    return
  }

  if (action === "reset-view") {
    state.plot.view = null
    renderPlot(runtime.lastComputed)
    persistState()
    announce("绘图视图已重置。")
    return
  }

  if (action === "export-svg") {
    if (!runtime.lastPlotSvg) return
    downloadTextFile(`${safeFileName(state.title || "plot")}.svg`, runtime.lastPlotSvg, "image/svg+xml;charset=utf-8")
    announce("SVG 图像已导出。")
    return
  }

  if (action === "export-png") {
    exportPlotAsPng()
    return
  }

  if (action === "export-pdf") {
    printPlotToPdf()
    return
  }

  if (action === "export-md") {
    const content = getRenderedDocumentArtifacts().markdown
    downloadTextFile(`${safeFileName(state.title || "report")}.md`, content, "text/markdown;charset=utf-8")
    announce("Markdown 文档已导出。")
    return
  }

  if (action === "export-html") {
    const html = createStandaloneDocumentHtml()
    downloadTextFile(`${safeFileName(state.title || "report")}.html`, html, "text/html;charset=utf-8")
    announce("HTML 文档已导出。")
    return
  }

  if (action === "export-docx") {
    exportDocumentAsDocx()
    return
  }

  if (action === "export-docx-template") {
    exportDocumentAsTemplateDocx()
    return
  }

  if (action === "print-doc") {
    printDocumentPreview()
  }
}

function handleTableFocus(event) {
  const input = event.target.closest(".cell-input")
  if (!input) return
  runtime.activeCell = {
    row: Number(input.dataset.row),
    col: Number(input.dataset.col),
  }
  updateActiveCellIndicator()
  applyTableWarnings(runtime.lastComputed)
}

function handleTableInput(event) {
  const cell = event.target.closest(".cell-input")
  if (cell) {
    const row = Number(cell.dataset.row)
    const col = Number(cell.dataset.col)
    state.rows[row][col] = cell.value
    refresh({ renderTable: false, renderPlotControls: false, syncInputs: false })
    return
  }

  const header = event.target.closest(".header-input")
  if (header) {
    const col = Number(header.dataset.col)
    state.columns[col].name = header.value || `数据列 ${col + 1}`
    if (String(col) === state.plot.xCol && !dom.plotControls.querySelector('[data-plot-key="xLabel"]')?.matches(":focus")) {
      state.plot.xLabel = state.columns[col].name
    }
    if (String(col) === state.plot.yCol && !dom.plotControls.querySelector('[data-plot-key="yLabel"]')?.matches(":focus")) {
      state.plot.yLabel = state.columns[col].name
    }
    refresh({ renderTable: false, renderPlotControls: true, syncInputs: false })
    return
  }

  const unit = event.target.closest(".unit-input")
  if (unit) {
    const col = Number(unit.dataset.col)
    state.columns[col].unit = unit.value
    refresh({ renderTable: false, renderPlotControls: false, syncInputs: false })
  }
}

function handleSummaryInput(event) {
  const input = event.target.closest(".summary-config")
  if (!input) return
  const col = Number(input.dataset.col)
  const key = input.dataset.key
  if (!state.columns[col] || !key) return
  const focusSnapshot = captureControlState(input)

  if (key === "alias") {
    const rawAlias = input.value
    runtime.aliasDrafts[col] = rawAlias
    const normalizedAlias = normalizeAliasInput(rawAlias)

    if (normalizedAlias) {
      state.columns[col].alias = normalizedAlias
    }

    if (event.type === "change") {
      delete runtime.aliasDrafts[col]
    }
  } else {
    state.columns[col][key] = input.value
  }

  refresh({ renderTable: false, renderPlotControls: false, syncInputs: false })
  if (event.type === "input") {
    restoreControlState(focusSnapshot)
  }
}

function handlePlotControlChange(event) {
  const input = event.target.closest("[data-plot-key]")
  if (!input) return
  const key = input.dataset.plotKey
  if (!key) return
  const focusSnapshot = captureControlState(input)

  if (key === "degree") {
    state.plot.degree = clampInteger(input.value, 2, 6, 2)
  } else if (key === "legend") {
    state.plot.legend = input.value === "true"
  } else {
    state.plot[key] = input.value
  }

  if (["xCol", "yCol", "xError", "yError", "fit", "degree"].includes(key)) {
    state.plot.view = null
  }

  const shouldRenderPlotControls = ["xCol", "yCol", "xError", "yError", "fit"].includes(key)
  refresh({ renderTable: false, renderPlotControls: shouldRenderPlotControls, syncInputs: false })
  if (shouldRenderPlotControls && event.type === "input") {
    restoreControlState(focusSnapshot)
  }
}

function handleProjectImport(event) {
  const file = event.target.files?.[0]
  if (!file) return
  const reader = new FileReader()
  reader.onload = () => {
    try {
      const parsed = JSON.parse(String(reader.result || "{}"))
      state = normalizeState(parsed)
      runtime.activeCell = null
      runtime.aliasDrafts = {}
      refresh({ renderTable: true, renderPlotControls: true, syncInputs: true })
      announce(`已导入项目：${file.name}`)
    } catch (error) {
      console.error(error)
      announce("导入失败：JSON 格式无效。")
    } finally {
      dom.projectFile.value = ""
    }
  }
  reader.readAsText(file)
}

function handleTemplateImport(event) {
  const file = event.target.files?.[0]
  if (!file) return

  const reader = new FileReader()
  reader.onload = () => {
    try {
      runtime.docxTemplate = {
        name: file.name,
        bytes: new Uint8Array(reader.result),
      }
      announce(`已载入 DOCX 模板：${file.name}`)
    } catch (error) {
      console.error(error)
      announce("DOCX 模板导入失败。")
    } finally {
      dom.templateFile.value = ""
    }
  }
  reader.onerror = () => {
    console.error(reader.error)
    announce("DOCX 模板导入失败。")
    dom.templateFile.value = ""
  }
  reader.readAsArrayBuffer(file)
}

function handlePlotWheel(event) {
  if (!runtime.lastPlotContext) return
  const svg = dom.plotStage.querySelector("svg")
  if (!svg) return
  event.preventDefault()

  const mouse = getMouseDataCoordinate(
    event,
    svg,
    runtime.lastPlotContext.view,
    getRenderedSvgViewportRect(svg),
  )
  if (!mouse) return

  const zoomFactor = event.deltaY < 0 ? 0.88 : 1.14
  const nextView = zoomPlotView(runtime.lastPlotContext.view, mouse.dataX, mouse.dataY, zoomFactor)
  state.plot.view = nextView
  renderPlot(runtime.lastComputed)
  syncDocumentPreviewAfterPlotChange()
  persistState()
}

function handlePlotMouseDown(event) {
  if (!runtime.lastPlotContext) return
  const svg = dom.plotStage.querySelector("svg")
  if (!svg) return
  const viewRect = getRenderedSvgViewportRect(svg)
  const mouse = getMouseDataCoordinate(event, svg, runtime.lastPlotContext.view, viewRect)
  if (!mouse?.inside) return

  runtime.dragging = {
    startX: event.clientX,
    startY: event.clientY,
    view: { ...runtime.lastPlotContext.view },
    viewRect,
  }
  dom.plotStage.classList.add("dragging")
}

function handleWindowMouseMove(event) {
  if (!runtime.dragging || !runtime.lastPlotContext) return

  const { viewRect, view } = runtime.dragging
  const plotWidth = viewRect.width * (PLOT_DIMENSION.width - PLOT_DIMENSION.margin.left - PLOT_DIMENSION.margin.right) / PLOT_DIMENSION.width
  const plotHeight = viewRect.height * (PLOT_DIMENSION.height - PLOT_DIMENSION.margin.top - PLOT_DIMENSION.margin.bottom) / PLOT_DIMENSION.height
  if (plotWidth <= 0 || plotHeight <= 0) return
  const xSpan = view.xMax - view.xMin
  const ySpan = view.yMax - view.yMin

  const deltaXData = ((event.clientX - runtime.dragging.startX) / plotWidth) * xSpan
  const deltaYData = ((event.clientY - runtime.dragging.startY) / plotHeight) * ySpan

  state.plot.view = {
    xMin: view.xMin - deltaXData,
    xMax: view.xMax - deltaXData,
    yMin: view.yMin + deltaYData,
    yMax: view.yMax + deltaYData,
  }
  renderPlot(runtime.lastComputed)
  scheduleDocumentPreviewSync()
}

function handleWindowMouseUp() {
  if (!runtime.dragging) return
  runtime.dragging = null
  dom.plotStage.classList.remove("dragging")
  syncDocumentPreviewAfterPlotChange()
  persistState()
}

function insertConstant(value) {
  if (runtime.activeCell) {
    state.rows[runtime.activeCell.row][runtime.activeCell.col] = value
    const input = dom.dataTable.querySelector(`.cell-input[data-row="${runtime.activeCell.row}"][data-col="${runtime.activeCell.col}"]`)
    if (input) {
      input.value = value
    }
    refresh({ renderTable: false, renderPlotControls: false, syncInputs: false })
    announce(`常数 ${value} 已填入当前单元格。`)
    return
  }

  if (navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(value)
      .then(() => announce(`常数 ${value} 已复制到剪贴板。`))
      .catch(() => announce("当前浏览器拒绝了剪贴板写入。"))
  } else {
    announce("当前浏览器不支持自动复制，请先选中一个单元格。")
  }
}

function addColumn() {
  const index = state.columns.length
  state.columns.push(createColumnConfig(index))
  state.rows = state.rows.map((row) => [...row, ""])
  if (String(index - 1) === state.plot.yCol) {
    state.plot.yLabel = state.columns[index]?.name || "Y"
  }
}

function removeColumn(columnIndex) {
  state.columns.splice(columnIndex, 1)
  state.rows = state.rows.map((row) => row.filter((_, index) => index !== columnIndex))
  if (runtime.activeCell?.col === columnIndex) runtime.activeCell = null
  else if (runtime.activeCell && runtime.activeCell.col > columnIndex) runtime.activeCell.col -= 1
  runtime.aliasDrafts = reindexAliasDrafts(runtime.aliasDrafts, columnIndex)
  reindexColumnsAndPlot(columnIndex)
}

function reindexColumnsAndPlot(removedIndex) {
  state.columns = state.columns.map((column, index) => ({
    ...column,
    alias: sanitizeAlias(column.alias || `col${index + 1}`, index),
  }))

  const maxIndex = state.columns.length - 1
  state.plot.xCol = shiftColumnSelection(state.plot.xCol, removedIndex, maxIndex)
  state.plot.yCol = shiftColumnSelection(state.plot.yCol, removedIndex, maxIndex)
  state.plot.xError = shiftErrorSelection(state.plot.xError, removedIndex, maxIndex)
  state.plot.yError = shiftErrorSelection(state.plot.yError, removedIndex, maxIndex)
  state.plot.view = null
}

function collectPlotData(computed) {
  const xIndex = Number(state.plot.xCol)
  const yIndex = Number(state.plot.yCol)
  const points = []

  state.rows.forEach((row, rowIndex) => {
    const x = parseNumeric(row[xIndex])
    const y = parseNumeric(row[yIndex])
    if (x == null || y == null) return

    const xError = resolveErrorValue(state.plot.xError, rowIndex, computed)
    const yError = resolveErrorValue(state.plot.yError, rowIndex, computed)
    points.push({ rowIndex, x, y, xError, yError })
  })

  return { points }
}

function resolveErrorValue(source, rowIndex, computed) {
  if (!source) return 0
  if (String(source).startsWith("combined:")) {
    const index = Number(String(source).split(":")[1])
    return computed.columns[index]?.combined || 0
  }

  const numericIndex = Number(source)
  if (!Number.isInteger(numericIndex)) return 0
  const value = parseNumeric(state.rows[rowIndex]?.[numericIndex])
  return value == null ? 0 : Math.abs(value)
}

function calculateFit(points, fitType, degree) {
  if (fitType === "none") {
    return {
      label: "仅散点",
      equation: "未启用拟合",
      r2: null,
      predict: null,
    }
  }

  if (fitType === "linear") {
    return linearFit(points)
  }

  if (fitType === "polynomial") {
    return polynomialFit(points, degree)
  }

  if (fitType === "log") {
    return logarithmicFit(points)
  }

  return {
    label: "未定义",
    equation: "未定义",
    r2: null,
    predict: null,
  }
}

function linearFit(points) {
  const regression = linearRegression(points)
  if (!regression) {
    return invalidFit("线性拟合失败：横轴方差过小。")
  }

  const { slope, intercept } = regression
  const predict = (x) => slope * x + intercept

  return {
    label: "线性拟合",
    equation: `y = ${formatAuto(slope)}x ${intercept >= 0 ? "+" : "-"} ${formatAuto(Math.abs(intercept))}`,
    r2: calculateR2(points, predict),
    predict,
  }
}

function polynomialFit(points, degree) {
  const order = clampInteger(degree, 2, 6, 2)
  const size = order + 1
  const matrix = Array.from({ length: size }, () => Array.from({ length: size }, () => 0))
  const vector = Array.from({ length: size }, () => 0)

  for (let row = 0; row < size; row += 1) {
    for (let col = 0; col < size; col += 1) {
      matrix[row][col] = points.reduce((sum, point) => sum + point.x ** (row + col), 0)
    }
    vector[row] = points.reduce((sum, point) => sum + point.y * point.x ** row, 0)
  }

  const coefficients = solveLinearSystem(matrix, vector)
  if (!coefficients) {
    return invalidFit("多项式拟合失败：矩阵不可逆。")
  }

  const predict = (x) => coefficients.reduce((sum, coefficient, index) => sum + coefficient * x ** index, 0)
  const equationTerms = coefficients
    .map((coefficient, index) => ({ coefficient, index }))
    .reverse()
    .map(({ coefficient, index }) => {
      const abs = formatAuto(Math.abs(coefficient))
      if (index === 0) return `${coefficient >= 0 ? "+" : "-"} ${abs}`
      if (index === 1) return `${coefficient >= 0 ? "+" : "-"} ${abs}x`
      return `${coefficient >= 0 ? "+" : "-"} ${abs}x^${index}`
    })
    .join(" ")
    .replace(/^\+\s*/, "")

  return {
    label: `${order} 阶多项式拟合`,
    equation: `y = ${equationTerms}`,
    r2: calculateR2(points, predict),
    predict,
  }
}

function logarithmicFit(points) {
  const valid = points.filter((point) => point.x > 0)
  if (valid.length < 2) {
    return invalidFit("对数拟合需要横轴全部大于 0。")
  }

  const transformed = valid.map((point) => ({ x: Math.log(point.x), y: point.y }))
  const regression = linearRegression(transformed)
  if (!regression) {
    return invalidFit("对数拟合失败。")
  }

  const { slope: actualSlope, intercept: actualIntercept } = regression
  const predict = (x) => actualSlope * Math.log(x) + actualIntercept

  return {
    label: "对数拟合",
    equation: `y = ${formatAuto(actualSlope)}ln(x) ${actualIntercept >= 0 ? "+" : "-"} ${formatAuto(Math.abs(actualIntercept))}`,
    r2: calculateR2(valid, predict),
    predict,
  }
}

function invalidFit(message) {
  return {
    label: "拟合失败",
    equation: message,
    r2: null,
    predict: null,
  }
}

function calculateR2(points, predict) {
  if (!predict) return null
  const meanY = points.reduce((sum, point) => sum + point.y, 0) / points.length
  const ssRes = points.reduce((sum, point) => sum + (point.y - predict(point.x)) ** 2, 0)
  const ssTot = points.reduce((sum, point) => sum + (point.y - meanY) ** 2, 0)
  if (ssTot < 1e-12) return ssRes < 1e-12 ? 1 : 0
  return 1 - ssRes / ssTot
}

function buildDataDomain(points) {
  const xs = points.flatMap((point) => [point.x - point.xError, point.x + point.xError])
  const ys = points.flatMap((point) => [point.y - point.yError, point.y + point.yError])
  let xMin = Math.min(...xs)
  let xMax = Math.max(...xs)
  let yMin = Math.min(...ys)
  let yMax = Math.max(...ys)

  if (xMin === xMax) {
    xMin -= 1
    xMax += 1
  }
  if (yMin === yMax) {
    yMin -= 1
    yMax += 1
  }

  const xPad = (xMax - xMin) * 0.1
  const yPad = (yMax - yMin) * 0.12
  return {
    xMin: xMin - xPad,
    xMax: xMax + xPad,
    yMin: yMin - yPad,
    yMax: yMax + yPad,
  }
}

function normalizePlotView(view, domain) {
  if (!isValidPlotView(view)) return { ...domain }
  return {
    xMin: Math.min(view.xMin, view.xMax - 1e-9),
    xMax: Math.max(view.xMax, view.xMin + 1e-9),
    yMin: Math.min(view.yMin, view.yMax - 1e-9),
    yMax: Math.max(view.yMax, view.yMin + 1e-9),
  }
}

function zoomPlotView(view, dataX, dataY, factor) {
  const xSpan = (view.xMax - view.xMin) * factor
  const ySpan = (view.yMax - view.yMin) * factor
  const xRatio = (dataX - view.xMin) / (view.xMax - view.xMin)
  const yRatio = (dataY - view.yMin) / (view.yMax - view.yMin)

  return {
    xMin: dataX - xSpan * xRatio,
    xMax: dataX + xSpan * (1 - xRatio),
    yMin: dataY - ySpan * yRatio,
    yMax: dataY + ySpan * (1 - yRatio),
  }
}

function buildPlotSvg(plotData, fit, view) {
  const { width, height, margin } = PLOT_DIMENSION
  const plotWidth = width - margin.left - margin.right
  const plotHeight = height - margin.top - margin.bottom

  const xTicks = createTicks(view.xMin, view.xMax, 6)
  const yTicks = createTicks(view.yMin, view.yMax, 6)

  const project = (x, y) => ({
    x: margin.left + ((x - view.xMin) / (view.xMax - view.xMin)) * plotWidth,
    y: height - margin.bottom - ((y - view.yMin) / (view.yMax - view.yMin)) * plotHeight,
  })

  const axisLabelX = `${state.plot.xLabel || state.columns[Number(state.plot.xCol)]?.name || "X"}${state.columns[Number(state.plot.xCol)]?.unit ? ` (${state.columns[Number(state.plot.xCol)].unit})` : ""}`
  const axisLabelY = `${state.plot.yLabel || state.columns[Number(state.plot.yCol)]?.name || "Y"}${state.columns[Number(state.plot.yCol)]?.unit ? ` (${state.columns[Number(state.plot.yCol)].unit})` : ""}`

  const horizontalGrid = yTicks.map((tick) => {
    const start = project(view.xMin, tick)
    const end = project(view.xMax, tick)
    return `
      <line x1="${start.x}" y1="${start.y}" x2="${end.x}" y2="${end.y}" stroke="rgba(28,36,49,0.1)" stroke-dasharray="4 8"/>
      <text x="${margin.left - 14}" y="${start.y + 4}" text-anchor="end" font-size="12" fill="#617082">${escapeHtml(formatAuto(tick))}</text>
    `
  }).join("")

  const verticalGrid = xTicks.map((tick) => {
    const start = project(tick, view.yMin)
    const end = project(tick, view.yMax)
    return `
      <line x1="${start.x}" y1="${start.y}" x2="${end.x}" y2="${end.y}" stroke="rgba(28,36,49,0.1)" stroke-dasharray="4 8"/>
      <text x="${start.x}" y="${height - margin.bottom + 24}" text-anchor="middle" font-size="12" fill="#617082">${escapeHtml(formatAuto(tick))}</text>
    `
  }).join("")

  const errorBars = plotData.points.map((point) => {
    const center = project(point.x, point.y)
    const parts = []
    if (point.xError > 0) {
      const left = project(point.x - point.xError, point.y)
      const right = project(point.x + point.xError, point.y)
      parts.push(`<line x1="${left.x}" y1="${center.y}" x2="${right.x}" y2="${center.y}" stroke="#0d6c68" stroke-width="1.4"/>`)
      parts.push(`<line x1="${left.x}" y1="${center.y - 5}" x2="${left.x}" y2="${center.y + 5}" stroke="#0d6c68" stroke-width="1.4"/>`)
      parts.push(`<line x1="${right.x}" y1="${center.y - 5}" x2="${right.x}" y2="${center.y + 5}" stroke="#0d6c68" stroke-width="1.4"/>`)
    }
    if (point.yError > 0) {
      const bottom = project(point.x, point.y - point.yError)
      const top = project(point.x, point.y + point.yError)
      parts.push(`<line x1="${center.x}" y1="${bottom.y}" x2="${center.x}" y2="${top.y}" stroke="#0d6c68" stroke-width="1.4"/>`)
      parts.push(`<line x1="${center.x - 5}" y1="${bottom.y}" x2="${center.x + 5}" y2="${bottom.y}" stroke="#0d6c68" stroke-width="1.4"/>`)
      parts.push(`<line x1="${center.x - 5}" y1="${top.y}" x2="${center.x + 5}" y2="${top.y}" stroke="#0d6c68" stroke-width="1.4"/>`)
    }
    return parts.join("")
  }).join("")

  const pointDots = plotData.points.map((point) => {
    const location = project(point.x, point.y)
    return `<circle cx="${location.x}" cy="${location.y}" r="5.4" fill="#1c2431" stroke="#fffaf0" stroke-width="2"/>`
  }).join("")

  const fitPath = fit.predict ? buildFitPath(fit.predict, project, view) : ""
  const legend = state.plot.legend ? `
    <g transform="translate(${width - 226}, ${margin.top})">
      <rect width="196" height="74" rx="18" fill="rgba(255,250,240,0.92)" stroke="rgba(28,36,49,0.12)"/>
      <circle cx="24" cy="24" r="5" fill="#1c2431"/>
      <text x="38" y="28" font-size="13" fill="#1c2431">测量散点</text>
      <line x1="18" y1="50" x2="30" y2="50" stroke="#d4652f" stroke-width="3"/>
      <text x="38" y="54" font-size="13" fill="#1c2431">${escapeHtml(fit.label)}</text>
    </g>
  ` : ""

  return `
    <svg viewBox="0 0 ${width} ${height}" preserveAspectRatio="xMidYMid meet" xmlns="http://www.w3.org/2000/svg" aria-label="scientific-plot">
      <defs>
        <marker id="axis-arrow" markerWidth="8" markerHeight="8" refX="6" refY="3" orient="auto">
          <path d="M0,0 L0,6 L6,3 z" fill="#1c2431"></path>
        </marker>
        <clipPath id="plot-area-clip">
          <rect x="${margin.left}" y="${margin.top}" width="${plotWidth}" height="${plotHeight}"></rect>
        </clipPath>
      </defs>
      <rect x="0" y="0" width="${width}" height="${height}" fill="transparent"></rect>
      ${horizontalGrid}
      ${verticalGrid}
      <line x1="${margin.left}" y1="${height - margin.bottom}" x2="${width - margin.right + 8}" y2="${height - margin.bottom}" stroke="#1c2431" stroke-width="2.4" marker-end="url(#axis-arrow)"/>
      <line x1="${margin.left}" y1="${height - margin.bottom}" x2="${margin.left}" y2="${margin.top - 8}" stroke="#1c2431" stroke-width="2.4" marker-end="url(#axis-arrow)"/>
      <text x="${margin.left + plotWidth / 2}" y="${height - 18}" text-anchor="middle" font-size="15" fill="#1c2431">${escapeHtml(axisLabelX)}</text>
      <text x="26" y="${margin.top + plotHeight / 2}" text-anchor="middle" font-size="15" fill="#1c2431" transform="rotate(-90 26 ${margin.top + plotHeight / 2})">${escapeHtml(axisLabelY)}</text>
      <g clip-path="url(#plot-area-clip)">
        ${errorBars}
        ${fitPath}
        ${pointDots}
      </g>
      ${legend}
    </svg>
  `
}

function buildFitPath(predict, project, view) {
  const samples = []
  const count = 180
  for (let index = 0; index < count; index += 1) {
    const x = view.xMin + ((view.xMax - view.xMin) * index) / (count - 1)
    const y = predict(x)
    if (!Number.isFinite(y)) continue
    const point = project(x, y)
    samples.push(`${index === 0 ? "M" : "L"}${point.x},${point.y}`)
  }
  return `<path d="${samples.join(" ")}" fill="none" stroke="#d4652f" stroke-width="3" stroke-linecap="round"/>`
}

function createTicks(min, max, targetCount) {
  const span = max - min
  const rough = span / targetCount
  const step = niceStep(rough)
  const start = Math.ceil(min / step) * step
  const ticks = []
  for (let value = start; value <= max + step * 0.5; value += step) {
    ticks.push(cleanFloatingPoint(value))
  }
  return ticks
}

function niceStep(value) {
  const exponent = Math.floor(Math.log10(value))
  const fraction = value / 10 ** exponent
  let niceFraction = 1
  if (fraction <= 1) niceFraction = 1
  else if (fraction <= 2) niceFraction = 2
  else if (fraction <= 5) niceFraction = 5
  else niceFraction = 10
  return niceFraction * 10 ** exponent
}

function getMouseDataCoordinate(event, svg, view, viewRect = null) {
  const activeViewRect = viewRect || getRenderedSvgViewportRect(svg)
  if (!activeViewRect.width || !activeViewRect.height) {
    return null
  }

  const scaleX = PLOT_DIMENSION.width / activeViewRect.width
  const scaleY = PLOT_DIMENSION.height / activeViewRect.height
  const svgX = (event.clientX - activeViewRect.left) * scaleX
  const svgY = (event.clientY - activeViewRect.top) * scaleY
  const inside = svgX >= PLOT_DIMENSION.margin.left
    && svgX <= PLOT_DIMENSION.width - PLOT_DIMENSION.margin.right
    && svgY >= PLOT_DIMENSION.margin.top
    && svgY <= PLOT_DIMENSION.height - PLOT_DIMENSION.margin.bottom

  const plotWidth = PLOT_DIMENSION.width - PLOT_DIMENSION.margin.left - PLOT_DIMENSION.margin.right
  const plotHeight = PLOT_DIMENSION.height - PLOT_DIMENSION.margin.top - PLOT_DIMENSION.margin.bottom

  const xRatio = (svgX - PLOT_DIMENSION.margin.left) / plotWidth
  const yRatio = (svgY - PLOT_DIMENSION.margin.top) / plotHeight
  return {
    inside,
    dataX: view.xMin + xRatio * (view.xMax - view.xMin),
    dataY: view.yMax - yRatio * (view.yMax - view.yMin),
  }
}

function getRenderedSvgViewportRect(svg) {
  const rect = svg.getBoundingClientRect()
  const viewBox = String(svg.getAttribute("viewBox") || "")
    .trim()
    .split(/\s+/)
    .map((value) => Number(value))
    .filter((value) => Number.isFinite(value))

  const viewBoxWidth = viewBox[2] || PLOT_DIMENSION.width
  const viewBoxHeight = viewBox[3] || PLOT_DIMENSION.height
  if (!rect.width || !rect.height || !viewBoxWidth || !viewBoxHeight) {
    return {
      left: rect.left,
      top: rect.top,
      width: rect.width,
      height: rect.height,
    }
  }

  const preserveAspectRatio = parsePreserveAspectRatio(svg.getAttribute("preserveAspectRatio"))
  if (preserveAspectRatio.mode === "none") {
    return {
      left: rect.left,
      top: rect.top,
      width: rect.width,
      height: rect.height,
    }
  }

  const scale = preserveAspectRatio.mode === "slice"
    ? Math.max(rect.width / viewBoxWidth, rect.height / viewBoxHeight)
    : Math.min(rect.width / viewBoxWidth, rect.height / viewBoxHeight)
  const renderedWidth = viewBoxWidth * scale
  const renderedHeight = viewBoxHeight * scale
  const offsetX = resolvePreserveAspectRatioOffset(rect.width, renderedWidth, preserveAspectRatio.alignX)
  const offsetY = resolvePreserveAspectRatioOffset(rect.height, renderedHeight, preserveAspectRatio.alignY)

  return {
    left: rect.left + offsetX,
    top: rect.top + offsetY,
    width: renderedWidth,
    height: renderedHeight,
  }
}

function parsePreserveAspectRatio(value) {
  const normalized = String(value || "").trim()
  if (!normalized) {
    return { mode: "meet", alignX: "mid", alignY: "mid" }
  }

  const parts = normalized.split(/\s+/)
  const alignPart = parts[0] || "xMidYMid"
  if (alignPart === "none") {
    return { mode: "none", alignX: "min", alignY: "min" }
  }

  const mode = parts.includes("slice") ? "slice" : "meet"
  return {
    mode,
    alignX: alignPart.includes("xMax") ? "max" : alignPart.includes("xMin") ? "min" : "mid",
    alignY: alignPart.includes("YMax") ? "max" : alignPart.includes("YMin") ? "min" : "mid",
  }
}

function resolvePreserveAspectRatioOffset(outerSize, innerSize, align) {
  if (align === "max") {
    return outerSize - innerSize
  }
  if (align === "mid") {
    return (outerSize - innerSize) / 2
  }
  return 0
}

function buildTemplateTokens(columns) {
  const tokens = {}
  columns.forEach((column) => {
    assignColumnTemplateTokens(tokens, column.alias, column)
  })

  const xColumn = columns[Number(state.plot.xCol)]
  const yColumn = columns[Number(state.plot.yCol)]
  if (!Object.prototype.hasOwnProperty.call(tokens, "x.mean") && xColumn) {
    assignColumnTemplateTokens(tokens, "x", xColumn)
  }
  if (!Object.prototype.hasOwnProperty.call(tokens, "y.mean") && yColumn) {
    assignColumnTemplateTokens(tokens, "y", yColumn)
  }

  tokens["table.data"] = buildDataTableMarkdown()
  tokens["table.summary"] = buildSummaryTableMarkdown(columns)
  return tokens
}

function buildDocumentTokens(computed = runtime.lastComputed) {
  const tokens = buildTemplateTokens(computed?.columns || [])
  assignCurrentPlotTokens(tokens)
  assignSavedAssetTokens(tokens)
  return tokens
}

function assignColumnTemplateTokens(tokens, alias, column) {
  tokens[`${alias}.n`] = String(column.count)
  tokens[`${alias}.mean`] = formatAuto(column.mean)
  tokens[`${alias}.std_dev`] = formatAuto(column.stdDev)
  tokens[`${alias}.uncertainty_a`] = formatAuto(column.uncertaintyA)
  tokens[`${alias}.uncertainty_b`] = formatAuto(column.uncertaintyB)
  tokens[`${alias}.combined`] = column.rounded.uncertaintyText
  tokens[`${alias}.extended`] = formatAuto(column.extended)
  tokens[`${alias}.result`] = column.rounded.expression
  tokens[`${alias}.unit`] = column.unit || "-"
}

function assignCurrentPlotTokens(tokens) {
  const plotMeta = runtime.lastPlotMeta || buildPlotMeta()
  tokens["plot.current"] = "[[asset:plot.current]]"
  assignPlotTokenBundle(tokens, "plot", plotMeta)
}

function assignSavedAssetTokens(tokens) {
  state.document.assets.forEach((asset) => {
    if (asset.type === "plot") {
      tokens[asset.token] = `[[asset:${asset.token}]]`
      return
    }

    tokens[asset.token] = asset.markdown || "| - |"
  })
}

function assignPlotTokenBundle(tokens, prefix, meta) {
  tokens[`${prefix}.label`] = meta.label || "-"
  tokens[`${prefix}.equation`] = meta.equation || "-"
  tokens[`${prefix}.r2`] = meta.r2 == null ? "-" : meta.r2.toFixed(5)
  tokens[`${prefix}.points`] = String(meta.pointCount || 0)
  tokens[`${prefix}.x_label`] = meta.xLabel || "-"
  tokens[`${prefix}.y_label`] = meta.yLabel || "-"
  tokens[`${prefix}.x_min`] = Number.isFinite(meta.view?.xMin) ? formatAuto(meta.view.xMin) : "-"
  tokens[`${prefix}.x_max`] = Number.isFinite(meta.view?.xMax) ? formatAuto(meta.view.xMax) : "-"
  tokens[`${prefix}.y_min`] = Number.isFinite(meta.view?.yMin) ? formatAuto(meta.view.yMin) : "-"
  tokens[`${prefix}.y_max`] = Number.isFinite(meta.view?.yMax) ? formatAuto(meta.view.yMax) : "-"
}

function buildPlotMeta(overrides = {}) {
  const xIndex = Number(state.plot.xCol)
  const yIndex = Number(state.plot.yCol)
  const xColumn = state.columns[xIndex]
  const yColumn = state.columns[yIndex]

  return normalizePlotMeta({
    label: overrides.label ?? "未定义",
    equation: overrides.equation ?? "未定义",
    r2: overrides.r2 ?? null,
    pointCount: overrides.pointCount ?? 0,
    view: overrides.view ?? state.plot.view ?? null,
    xLabel: overrides.xLabel ?? `${state.plot.xLabel || xColumn?.name || "X"}${xColumn?.unit ? ` (${xColumn.unit})` : ""}`,
    yLabel: overrides.yLabel ?? `${state.plot.yLabel || yColumn?.name || "Y"}${yColumn?.unit ? ` (${yColumn.unit})` : ""}`,
  })
}

function normalizePlotMeta(rawMeta) {
  return {
    label: String(rawMeta?.label || "未定义"),
    equation: String(rawMeta?.equation || "未定义"),
    r2: Number.isFinite(rawMeta?.r2) ? Number(rawMeta.r2) : null,
    pointCount: Number.isFinite(rawMeta?.pointCount) ? Number(rawMeta.pointCount) : 0,
    xLabel: String(rawMeta?.xLabel || "X"),
    yLabel: String(rawMeta?.yLabel || "Y"),
    view: isValidPlotView(rawMeta?.view) ? { ...rawMeta.view } : null,
  }
}

function buildDataTableMarkdown() {
  const headers = state.columns.map((column) => escapeMarkdownTableCell(
    `${column.name}${column.unit ? ` (${column.unit})` : ""}`,
  ))
  const divider = state.columns.map(() => "---")
  const rows = state.rows
    .filter((row) => row.some((cell) => String(cell || "").trim()))
    .map((row) => state.columns.map((_, index) => escapeMarkdownTableCell(row[index] || "")))

  if (!rows.length) {
    rows.push(state.columns.map(() => "-"))
  }

  return [
    `| ${headers.join(" | ")} |`,
    `| ${divider.join(" | ")} |`,
    ...rows.map((row) => `| ${row.join(" | ")} |`),
  ].join("\n")
}

function buildSummaryTableMarkdown(columns) {
  const headers = ["列名", "别名", "n", "平均值", "合成不确定度", "最终结果", "单位"]
  const rows = columns.map((column) => [
    column.name,
    column.alias,
    column.count,
    formatAuto(column.mean),
    column.rounded.uncertaintyText,
    column.rounded.expression,
    column.unit || "-",
  ].map(escapeMarkdownTableCell))

  return [
    `| ${headers.map(escapeMarkdownTableCell).join(" | ")} |`,
    "| --- | --- | --- | --- | --- | --- | --- |",
    ...rows.map((row) => `| ${row.join(" | ")} |`),
  ].join("\n")
}

function escapeMarkdownTableCell(value) {
  const normalized = String(value ?? "")
    .replace(/\|/g, "\\|")
    .replace(/\r?\n/g, " ")
    .trim()
  return normalized || "-"
}

function buildDocumentTokenList(tokens) {
  return Object.entries(tokens)
    .sort(([leftKey], [rightKey]) => {
      const leftPriority = getDocumentTokenPriority(leftKey)
      const rightPriority = getDocumentTokenPriority(rightKey)
      return leftPriority - rightPriority || leftKey.localeCompare(rightKey, "zh-CN")
    })
    .map(([key, value]) => `
      <div class="token-row">
        <div class="token-row-main">
          <code>{{${escapeHtml(key)}}}</code>
          <span>${escapeHtml(describeDocumentTokenValue(key, value))}</span>
        </div>
        <div class="token-row-actions">
          <button type="button" class="tiny-button ghost" data-action="insert-doc-snippet" data-snippet="${escapeAttribute(`{{${key}}}`)}">插入</button>
        </div>
      </div>
    `)
    .join("")
}

function getDocumentTokenPriority(key) {
  if (Object.prototype.hasOwnProperty.call(DOC_BLOCK_TOKEN_INFO, key)) return 0
  if (key.startsWith("plot.") && key !== "plot.current") return 1
  if (isDocumentAssetToken(key)) return 2
  return 3
}

function describeDocumentTokenValue(key, value) {
  if (Object.prototype.hasOwnProperty.call(DOC_BLOCK_TOKEN_INFO, key)) {
    return DOC_BLOCK_TOKEN_INFO[key]
  }

  const asset = findDocumentAssetByToken(key)
  if (asset) {
    return `${asset.title}（已保存快照）`
  }

  const normalized = String(value ?? "").replace(/\s+/g, " ").trim()
  if (!normalized) return "-"
  return normalized.length > 72 ? `${normalized.slice(0, 72)}...` : normalized
}

function insertDocumentSnippet(snippet) {
  const normalizedSnippet = String(snippet || "").trim()
  if (!normalizedSnippet) return

  const currentValue = dom.docInput.value
  const start = typeof dom.docInput.selectionStart === "number" ? dom.docInput.selectionStart : currentValue.length
  const end = typeof dom.docInput.selectionEnd === "number" ? dom.docInput.selectionEnd : currentValue.length
  const tokenKey = extractDocumentSnippetKey(normalizedSnippet)
  const isBlockSnippet = tokenKey && Object.prototype.hasOwnProperty.call(DOC_BLOCK_TOKEN_INFO, tokenKey)
  const prefix = isBlockSnippet && start > 0 && currentValue[start - 1] !== "\n" ? "\n" : ""
  const suffix = isBlockSnippet && currentValue[end] !== "\n" ? "\n" : ""
  const insertion = `${prefix}${normalizedSnippet}${suffix}`
  const nextValue = `${currentValue.slice(0, start)}${insertion}${currentValue.slice(end)}`
  const cursor = start + insertion.length

  state.document.text = nextValue
  dom.docInput.value = nextValue
  dom.docInput.focus({ preventScroll: true })
  if (typeof dom.docInput.setSelectionRange === "function") {
    dom.docInput.setSelectionRange(cursor, cursor)
  }
  renderDocument(runtime.lastComputed, false)
  persistState()
  announce("已插入文档片段。")
}

function extractDocumentSnippetKey(snippet) {
  const match = String(snippet || "").trim().match(/^\{\{\s*([^}]+)\s*\}\}$/)
  return match ? match[1].trim() : ""
}

function saveTableAsset(kind) {
  const computed = runtime.lastComputed || computeAll()
  const title = kind === "summary"
    ? `统计表快照 ${getNextDocumentAssetIndex("table.summary_")}`
    : `数据表快照 ${getNextDocumentAssetIndex("table.data_")}`
  const token = createDocumentAssetToken(kind === "summary" ? "table.summary_" : "table.data_")
  const markdown = kind === "summary"
    ? buildSummaryTableMarkdown(computed.columns)
    : buildDataTableMarkdown()

  state.document.assets.push({
    type: "table",
    kind,
    token,
    title,
    markdown,
  })
  renderDocument(computed, false)
  persistState()
  announce(`已保存${kind === "summary" ? "统计表" : "数据表"}快照：{{${token}}}`)
}

function savePlotAsset() {
  if (!runtime.lastPlotSvg || !runtime.lastPlotMeta) {
    announce("当前还没有可保存的绘图。")
    return
  }

  const token = createDocumentAssetToken("plot.saved_")
  const title = `绘图快照 ${getNextDocumentAssetIndex("plot.saved_")}`
  state.document.assets.push({
    type: "plot",
    token,
    title,
    svg: runtime.lastPlotSvg,
    meta: normalizePlotMeta(runtime.lastPlotMeta),
  })
  renderDocument(runtime.lastComputed, false)
  persistState()
  announce(`已保存绘图快照：{{${token}}}`)
}

function createDocumentAssetToken(prefix) {
  return `${prefix}${getNextDocumentAssetIndex(prefix)}`
}

function getNextDocumentAssetIndex(prefix) {
  let index = 1
  const existingTokens = new Set(state.document.assets.map((asset) => asset.token))
  while (existingTokens.has(`${prefix}${index}`)) {
    index += 1
  }
  return index
}

function isDocumentAssetToken(token) {
  return state.document.assets.some((asset) => asset.token === token)
}

function findDocumentAssetByToken(token) {
  return state.document.assets.find((asset) => asset.token === token) || null
}

function applyTemplateTokens(text, tokens) {
  return String(text).replace(/\{\{\s*([^}]+)\s*\}\}/g, (_, key) => {
    const normalized = String(key).trim()
    return tokens[normalized] ?? `[[未定义变量:${normalized}]]`
  })
}

function renderMarkdown(markdown) {
  const lines = String(markdown).replace(/\r/g, "").split("\n")
  let html = ""
  let inList = false
  let inCode = false
  let codeBuffer = []
  let tableBuffer = []

  const flushList = () => {
    if (inList) {
      html += "</ul>"
      inList = false
    }
  }

  const flushCode = () => {
    if (codeBuffer.length) {
      html += `<pre><code>${escapeHtml(codeBuffer.join("\n"))}</code></pre>`
      codeBuffer = []
    }
  }

  const flushTable = () => {
    if (!tableBuffer.length) return
    const rows = tableBuffer.map((row) => row.split("|").slice(1, -1).map((cell) => cell.trim()))
    const header = rows[0] || []
    const body = rows.slice(1).filter((row) => !row.every((cell) => /^:?-{3,}:?$/.test(cell)))
    html += `
      <table>
        <thead><tr>${header.map((cell) => `<th>${formatInline(cell)}</th>`).join("")}</tr></thead>
        <tbody>${body.map((row) => `<tr>${row.map((cell) => `<td>${formatInline(cell)}</td>`).join("")}</tr>`).join("")}</tbody>
      </table>
    `
    tableBuffer = []
  }

  lines.forEach((line) => {
    const trimmed = line.trim()

    if (/^```/.test(line.trim())) {
      flushTable()
      flushList()
      if (inCode) {
        flushCode()
        inCode = false
      } else {
        inCode = true
      }
      return
    }

    if (inCode) {
      codeBuffer.push(line)
      return
    }

    const assetMatch = trimmed.match(/^\[\[asset:([a-z0-9_.-]+)\]\]$/i)
    if (assetMatch) {
      flushCode()
      flushTable()
      flushList()
      html += renderDocumentAssetBlock(assetMatch[1])
      return
    }

    if (/^\|.*\|$/.test(trimmed)) {
      flushList()
      tableBuffer.push(trimmed)
      return
    }

    flushTable()

    if (!trimmed) {
      flushList()
      html += "<p></p>"
      return
    }

    if (/^\#\#\#\s+/.test(line)) {
      flushList()
      html += `<h3>${formatInline(line.replace(/^\#\#\#\s+/, ""))}</h3>`
      return
    }

    if (/^\#\#\s+/.test(line)) {
      flushList()
      html += `<h2>${formatInline(line.replace(/^\#\#\s+/, ""))}</h2>`
      return
    }

    if (/^\#\s+/.test(line)) {
      flushList()
      html += `<h1>${formatInline(line.replace(/^\#\s+/, ""))}</h1>`
      return
    }

    if (/^>\s?/.test(line)) {
      flushList()
      html += `<blockquote>${formatInline(line.replace(/^>\s?/, ""))}</blockquote>`
      return
    }

    if (/^-\s+/.test(line)) {
      if (!inList) {
        html += "<ul>"
        inList = true
      }
      html += `<li>${formatInline(line.replace(/^-\s+/, ""))}</li>`
      return
    }

    if (/^\$\$.*\$\$$/.test(trimmed)) {
      flushList()
      const source = `\\[${trimmed.slice(2, -2).trim()}\\]`
      html += `<div class="latex-block" data-latex-source="${escapeAttribute(source)}">${escapeHtml(source)}</div>`
      return
    }

    flushList()
    html += `<p>${formatInline(line)}</p>`
  })

  flushTable()
  flushList()
  flushCode()

  return html
}

function formatInline(text) {
  let output = escapeHtml(String(text))
  output = output.replace(/`([^`]+)`/g, "<code>$1</code>")
  output = output.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
  output = output.replace(/\*([^*]+)\*/g, "<em>$1</em>")
  output = output.replace(/\[([^\]]+)\]\(([^)]+)\)/g, '<a href="$2" target="_blank" rel="noreferrer">$1</a>')
  output = output.replace(/\$([^$]+)\$/g, (_, formula) => {
    const source = `\\(${formula}\\)`
    return `<span class="latex-inline" data-latex-source="${escapeAttribute(source)}">${escapeHtml(source)}</span>`
  })
  return output
}

function renderDocumentAssetBlock(assetKey) {
  if (assetKey === "plot.current") {
    return buildDocumentPlotMarkup()
  }

  const asset = findDocumentAssetByToken(assetKey)
  if (asset?.type === "plot") {
    return buildDocumentPlotMarkup(asset.svg, asset.title)
  }

  return `<div class="doc-asset-placeholder">未识别的文档块：${escapeHtml(assetKey)}</div>`
}

function buildDocumentPlotMarkup(svg = runtime.lastPlotSvg, caption = "当前实验绘图") {
  if (!svg) {
    return '<div class="doc-asset-placeholder" data-doc-block="plot.current">当前还没有可插入的绘图。请先在绘图区生成图像。</div>'
  }

  return `
    <figure class="doc-plot-block" data-doc-block="plot.current">
      ${svg}
      <figcaption>${escapeHtml(caption)}</figcaption>
    </figure>
  `
}

function scheduleMathTypeset() {
  if (runtime.mathTypesetTimer) {
    window.clearTimeout(runtime.mathTypesetTimer)
  }

  runtime.mathTypesetTimer = window.setTimeout(() => {
    void typesetDocumentMath()
  }, 40)
}

function scheduleDocumentPreviewSync() {
  if (!documentNeedsPlotSync()) return

  if (runtime.docPreviewSyncTimer) {
    window.clearTimeout(runtime.docPreviewSyncTimer)
  }

  runtime.docPreviewSyncTimer = window.setTimeout(() => {
    if (!runtime.lastComputed) return
    renderDocument(runtime.lastComputed, false)
  }, 80)
}

function syncDocumentPreviewAfterPlotChange() {
  if (!documentNeedsPlotSync() || !runtime.lastComputed) return

  if (runtime.docPreviewSyncTimer) {
    window.clearTimeout(runtime.docPreviewSyncTimer)
    runtime.docPreviewSyncTimer = null
  }

  renderDocument(runtime.lastComputed, false)
}

function documentNeedsPlotSync() {
  return /\{\{\s*plot\.[^}]+\s*\}\}/.test(state.document.text)
}

function typesetDocumentMath(retryCount = 0) {
  if (!dom.docPreview) return Promise.resolve()

  if (window.MathJax?.typesetPromise) {
    window.MathJax.typesetClear?.([dom.docPreview])
    return window.MathJax.typesetPromise([dom.docPreview]).catch((error) => {
      console.error("MathJax typeset failed", error)
    })
  }

  if (retryCount < 40) {
    return new Promise((resolve) => {
      window.setTimeout(() => {
        resolve(typesetDocumentMath(retryCount + 1))
      }, 100)
    })
  }

  return Promise.resolve()
}

function formatMeasurementResult(value, uncertainty, digits) {
  if (!Number.isFinite(value)) {
    return {
      valueText: "-",
      uncertaintyText: Number.isFinite(uncertainty) ? formatAuto(uncertainty) : "-",
      expression: "-",
      formula: "样本不足，无法给出平均值的最终表达式。",
    }
  }

  if (!Number.isFinite(uncertainty) || uncertainty <= 0) {
    const fallback = formatAuto(value)
    return {
      valueText: fallback,
      uncertaintyText: "0",
      expression: fallback,
      formula: "当前不确定度为 0，因此仅输出测量值本身。",
    }
  }

  const safeDigits = digits === 2 ? 2 : 1
  const uncertaintyRounded = roundUpSignificant(uncertainty, safeDigits)
  const place = safeDigits - 1 - Math.floor(Math.log10(Math.abs(uncertaintyRounded)))
  const valueRounded = roundHalfEven(value, place)
  const uncertaintyText = formatByPlace(uncertaintyRounded, place)
  const valueText = formatByPlace(valueRounded, place)

  return {
    valueText,
    uncertaintyText,
    expression: `${valueText} ± ${uncertaintyText}`,
    formula: `根据“只进不舍”，先将不确定度 ${formatAuto(uncertainty)} 修约为 ${uncertaintyText}；再依据“四舍六入五凑偶”把测量值 ${formatAuto(value)} 对齐到相同位次，得到 ${valueText}。`,
  }
}

function roundUpSignificant(value, digits) {
  if (!Number.isFinite(value) || value <= 0) return 0
  const exponent = Math.floor(Math.log10(Math.abs(value)))
  const scale = 10 ** (digits - 1 - exponent)
  return Math.ceil((value * scale) - 1e-12) / scale
}

function roundHalfEven(value, place) {
  if (!Number.isFinite(value)) return NaN
  const scale = 10 ** place
  const scaled = value * scale
  const sign = Math.sign(scaled) || 1
  const abs = Math.abs(scaled)
  const floor = Math.floor(abs)
  const fraction = abs - floor
  const epsilon = 1e-10

  let roundedInt = floor
  if (fraction > 0.5 + epsilon) {
    roundedInt = floor + 1
  } else if (Math.abs(fraction - 0.5) <= epsilon) {
    roundedInt = floor % 2 === 0 ? floor : floor + 1
  }

  return sign * roundedInt / scale
}

function formatByPlace(value, place) {
  if (!Number.isFinite(value)) return "-"
  if (place >= 0) {
    return cleanFloatingPoint(value).toFixed(place)
  }
  const factor = 10 ** (-place)
  return String(Math.round(value / factor) * factor)
}

function sampleStdDev(values) {
  if (values.length < 2) return 0
  const mean = values.reduce((sum, value) => sum + value, 0) / values.length
  const variance = values.reduce((sum, value) => sum + (value - mean) ** 2, 0) / (values.length - 1)
  return Math.sqrt(variance)
}

function linearRegression(points) {
  const n = points.length
  const sumX = points.reduce((sum, point) => sum + point.x, 0)
  const sumY = points.reduce((sum, point) => sum + point.y, 0)
  const sumXY = points.reduce((sum, point) => sum + point.x * point.y, 0)
  const sumXX = points.reduce((sum, point) => sum + point.x * point.x, 0)
  const denominator = n * sumXX - sumX ** 2

  if (Math.abs(denominator) < 1e-12) return null

  return {
    slope: (n * sumXY - sumX * sumY) / denominator,
    intercept: (sumY * sumXX - sumX * sumXY) / denominator,
  }
}

function solveLinearSystem(matrix, vector) {
  const size = vector.length
  const mat = matrix.map((row, rowIndex) => [...row, vector[rowIndex]])

  for (let pivot = 0; pivot < size; pivot += 1) {
    let maxRow = pivot
    for (let row = pivot + 1; row < size; row += 1) {
      if (Math.abs(mat[row][pivot]) > Math.abs(mat[maxRow][pivot])) {
        maxRow = row
      }
    }

    if (Math.abs(mat[maxRow][pivot]) < 1e-12) return null

    ;[mat[pivot], mat[maxRow]] = [mat[maxRow], mat[pivot]]

    const divisor = mat[pivot][pivot]
    for (let column = pivot; column <= size; column += 1) {
      mat[pivot][column] /= divisor
    }

    for (let row = 0; row < size; row += 1) {
      if (row === pivot) continue
      const factor = mat[row][pivot]
      for (let column = pivot; column <= size; column += 1) {
        mat[row][column] -= factor * mat[pivot][column]
      }
    }
  }

  return mat.map((row) => row[size])
}

function parseNumeric(value) {
  if (value == null) return null
  const normalized = String(value).trim().replace(/，/g, ",")
  if (!normalized) return null
  const numeric = Number(normalized.replace(/,/g, ""))
  return Number.isFinite(numeric) ? numeric : null
}

function countDecimalPlaces(raw) {
  const match = String(raw).trim().toLowerCase().match(/^[+-]?(?:\d+)?(?:\.(\d+))?(?:e([+-]?\d+))?$/)
  if (!match) return null
  const decimals = match[1]?.length || 0
  const exponent = Number(match[2] || 0)
  return Math.max(decimals - exponent, 0)
}

function countSignificantDigits(raw) {
  const normalized = String(raw).trim().toLowerCase()
  if (!normalized) return null
  const base = normalized.split("e")[0].replace(/[+-]/g, "").replace(".", "")
  const stripped = base.replace(/^0+/, "")
  return stripped.length || 1
}

function getMode(values) {
  if (!values.length) return null
  const counts = new Map()
  values.forEach((value) => {
    counts.set(value, (counts.get(value) || 0) + 1)
  })
  let winner = values[0]
  let max = 0
  counts.forEach((count, value) => {
    if (count > max) {
      winner = value
      max = count
    }
  })
  return winner
}

function formatAuto(value) {
  if (!Number.isFinite(value)) return "-"
  if (Math.abs(value) < 1e-12) return "0"
  if (Math.abs(value) >= 1e5 || Math.abs(value) < 1e-4) {
    return value.toExponential(4).replace(/\.?0+e/, "e")
  }
  return cleanFloatingPoint(value).toFixed(6).replace(/\.?0+$/, "")
}

function cleanFloatingPoint(value) {
  return Number.parseFloat(Number(value).toPrecision(12))
}

function clampInteger(value, min, max, fallback) {
  const parsed = Number.parseInt(value, 10)
  if (!Number.isInteger(parsed)) return fallback
  return Math.min(max, Math.max(min, parsed))
}

function sanitizeAlias(value, index) {
  const normalized = normalizeAliasInput(value)
  return normalized || `col${index + 1}`
}

function normalizeAliasInput(value) {
  return String(value || "")
    .trim()
    .replace(/[^\w\u4e00-\u9fa5]+/g, "_")
    .replace(/^_+|_+$/g, "")
}

function shiftColumnSelection(selection, removedIndex, maxIndex) {
  const numeric = Number(selection)
  if (!Number.isInteger(numeric)) return "0"
  if (numeric === removedIndex) return String(Math.min(removedIndex, maxIndex))
  if (numeric > removedIndex) return String(numeric - 1)
  return String(Math.min(numeric, maxIndex))
}

function shiftErrorSelection(selection, removedIndex, maxIndex) {
  if (!selection) return ""
  if (String(selection).startsWith("combined:")) {
    const index = Number(String(selection).split(":")[1])
    if (!Number.isInteger(index)) return ""
    if (index === removedIndex) return ""
    return `combined:${index > removedIndex ? index - 1 : index}`
  }
  return shiftColumnSelection(selection, removedIndex, maxIndex)
}

function isValidColumnSelection(value, columnCount) {
  const numeric = Number(value)
  return Number.isInteger(numeric) && numeric >= 0 && numeric < columnCount
}

function normalizeErrorSource(value, columnCount) {
  if (value == null || value === "") return ""
  if (String(value).startsWith("combined:")) {
    const index = Number(String(value).split(":")[1])
    return Number.isInteger(index) && index >= 0 && index < columnCount ? `combined:${index}` : ""
  }
  return isValidColumnSelection(value, columnCount) ? String(value) : ""
}

function isValidPlotView(value) {
  return value
    && Number.isFinite(value.xMin)
    && Number.isFinite(value.xMax)
    && Number.isFinite(value.yMin)
    && Number.isFinite(value.yMax)
    && value.xMax > value.xMin
    && value.yMax > value.yMin
}

function updateActiveCellIndicator() {
  if (!runtime.activeCell) {
    dom.activeCellLabel.textContent = "当前未选中单元格"
    return
  }

  const columnName = state.columns[runtime.activeCell.col]?.name || `列 ${runtime.activeCell.col + 1}`
  dom.activeCellLabel.textContent = `当前单元格：第 ${runtime.activeCell.row + 1} 行 / ${columnName}`
}

function syncHeaderAliases() {
  dom.dataTable.querySelectorAll(".header-meta code").forEach((node, index) => {
    node.textContent = state.columns[index]?.alias || `col${index + 1}`
  })
}

function captureControlState(element) {
  if (!(element instanceof HTMLElement)) return null

  let selector = ""

  if (element.classList.contains("summary-config")) {
    selector = `.summary-config[data-col="${element.dataset.col}"][data-key="${element.dataset.key}"]`
  } else if (element.dataset.plotKey) {
    selector = `[data-plot-key="${element.dataset.plotKey}"]`
  } else {
    return null
  }

  const supportsSelection = typeof element.selectionStart === "number" && typeof element.selectionEnd === "number"
  return {
    selector,
    start: supportsSelection ? element.selectionStart : null,
    end: supportsSelection ? element.selectionEnd : null,
    scrollTop: "scrollTop" in element ? element.scrollTop : null,
  }
}

function restoreControlState(snapshot) {
  if (!snapshot?.selector) return
  const target = document.querySelector(snapshot.selector)
  if (!(target instanceof HTMLElement)) return

  target.focus({ preventScroll: true })

  if (typeof target.setSelectionRange === "function" && snapshot.start != null && snapshot.end != null) {
    const valueLength = "value" in target ? String(target.value ?? "").length : 0
    const start = Math.min(snapshot.start, valueLength)
    const end = Math.min(snapshot.end, valueLength)
    target.setSelectionRange(start, end)
  }

  if (snapshot.scrollTop != null && "scrollTop" in target) {
    target.scrollTop = snapshot.scrollTop
  }
}

function getAliasInputValue(index, fallbackAlias) {
  if (Object.prototype.hasOwnProperty.call(runtime.aliasDrafts, index)) {
    return runtime.aliasDrafts[index]
  }
  return fallbackAlias
}

function reindexAliasDrafts(drafts, removedIndex) {
  const nextDrafts = {}
  Object.entries(drafts).forEach(([key, value]) => {
    const numericKey = Number(key)
    if (!Number.isInteger(numericKey) || numericKey === removedIndex) return
    const nextKey = numericKey > removedIndex ? numericKey - 1 : numericKey
    nextDrafts[nextKey] = value
  })
  return nextDrafts
}

function persistState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state))
  } catch (error) {
    console.error(error)
  }
}

function loadFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)
    return raw ? JSON.parse(raw) : null
  } catch (error) {
    console.error(error)
    return null
  }
}

function downloadTextFile(filename, content, type) {
  const blob = new Blob([content], { type })
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = filename
  document.body.append(anchor)
  anchor.click()
  anchor.remove()
  URL.revokeObjectURL(url)
}

function exportPlotAsPng() {
  if (!runtime.lastPlotSvg) return
  const svgBlob = new Blob([runtime.lastPlotSvg], { type: "image/svg+xml;charset=utf-8" })
  const url = URL.createObjectURL(svgBlob)
  const image = new Image()
  image.onload = () => {
    const canvas = document.createElement("canvas")
    canvas.width = PLOT_DIMENSION.width * 2
    canvas.height = PLOT_DIMENSION.height * 2
    const context = canvas.getContext("2d")
    context.fillStyle = "#fffaf0"
    context.fillRect(0, 0, canvas.width, canvas.height)
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    canvas.toBlob((blob) => {
      if (!blob) return
      const link = document.createElement("a")
      link.href = URL.createObjectURL(blob)
      link.download = `${safeFileName(state.title || "plot")}.png`
      document.body.append(link)
      link.click()
      link.remove()
      announce("PNG 图像已导出。")
    }, "image/png")
    URL.revokeObjectURL(url)
  }
  image.src = url
}

function printPlotToPdf() {
  if (!runtime.lastPlotSvg) return
  const printWindow = window.open("", "_blank", "width=1080,height=760")
  if (!printWindow) {
    announce("浏览器阻止了弹窗，无法导出 PDF。")
    return
  }
  printWindow.document.write(`
    <!DOCTYPE html>
    <html lang="zh-CN">
    <head>
      <meta charset="UTF-8">
      <title>Plot Export</title>
      <style>
        body { margin: 0; padding: 24px; font-family: "PingFang SC", sans-serif; background: #fffaf0; }
        svg { width: 100%; height: auto; }
      </style>
    </head>
    <body>${runtime.lastPlotSvg}</body>
    </html>
  `)
  printWindow.document.close()
  printWindow.focus()
  printWindow.print()
  announce("已打开打印窗口，可另存为 PDF。")
}

function printDocumentPreview() {
  const content = createStandaloneDocumentHtml()
  const printWindow = window.open("", "_blank", "width=960,height=760")
  if (!printWindow) {
    announce("浏览器阻止了弹窗，无法打印文档。")
    return
  }
  printWindow.document.write(content)
  printWindow.document.close()
  printWindow.focus()
  printWindow.print()
}

function getRenderedDocumentArtifacts() {
  const markdown = applyTemplateTokens(state.document.text, buildDocumentTokens(runtime.lastComputed))
  const previewNode = getPreparedPreviewNode(markdown)
  const preview = previewNode.innerHTML.trim() || renderMarkdown(markdown)
  return { markdown, preview }
}

function getPreparedPreviewNode(markdown = applyTemplateTokens(state.document.text, buildDocumentTokens(runtime.lastComputed))) {
  let previewNode = null

  if (dom.docPreview?.childNodes.length) {
    previewNode = dom.docPreview.cloneNode(true)
  } else {
    const template = document.createElement("article")
    template.innerHTML = renderMarkdown(markdown)
    previewNode = template
  }

  sanitizeExportPreviewNode(previewNode)
  return previewNode
}

function sanitizeExportPreviewNode(root) {
  if (!(root instanceof Element)) {
    return root
  }

  root.querySelectorAll("mjx-assistive-mml").forEach((node) => node.remove())
  root.querySelectorAll("[data-mathml]").forEach((node) => node.removeAttribute("data-mathml"))
  return root
}

function createStandaloneDocumentHtml() {
  const { preview } = getRenderedDocumentArtifacts()
  return `
    <!DOCTYPE html>
    <html lang="zh-CN">
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <title>${escapeHtml(state.title || "实验报告")}</title>
      <style>
        body { margin: 0; padding: 48px; font-family: "PingFang SC", "Microsoft YaHei", sans-serif; color: #1c2431; line-height: 1.7; }
        code, pre { font-family: "IBM Plex Mono", monospace; }
        pre { padding: 16px; border-radius: 12px; background: #f3efe3; overflow: auto; }
        blockquote { padding-left: 16px; border-left: 4px solid #0d6c68; color: #617082; margin: 0; }
        .doc-plot-block { margin: 18px 0; padding: 16px; border-radius: 18px; border: 1px solid rgba(28,36,49,0.12); background: rgba(255,255,255,0.8); }
        .doc-plot-block svg { width: 100%; height: auto; display: block; }
        .doc-plot-block figcaption { margin-top: 10px; text-align: center; color: #617082; font-size: 13px; }
        .doc-asset-placeholder { margin: 18px 0; padding: 14px 16px; border-radius: 16px; border: 1px dashed rgba(28,36,49,0.18); background: rgba(28,36,49,0.03); color: #617082; }
        .latex-inline, .latex-block { color: inherit; background: none; padding: 0; font-family: inherit; }
        .latex-block { display: block; margin: 18px 0; overflow-x: auto; text-align: center; }
        mjx-container[jax="SVG"] { color: #10161f; }
        mjx-container[jax="SVG"] svg { max-width: 100%; height: auto; }
        mjx-assistive-mml { display: none !important; }
        table { width: 100%; border-collapse: collapse; margin: 14px 0; }
        th, td { border: 1px solid rgba(28,36,49,0.15); padding: 8px 10px; text-align: left; }
      </style>
    </head>
    <body>${preview}</body>
    </html>
  `
}

async function exportDocumentAsDocx() {
  const title = state.title || "实验报告"
  try {
    if (runtime.lastComputed) {
      renderDocument(runtime.lastComputed, false)
    }
    await typesetDocumentMath()
    const blob = await buildDocxBlob(title)
    downloadBlob(`${safeFileName(title)}.docx`, blob)
    announce("DOCX 文档已导出。")
  } catch (error) {
    console.error(error)
    announce("DOCX 导出失败，请检查文档内容后重试。")
  }
}

async function exportDocumentAsTemplateDocx() {
  if (!runtime.docxTemplate?.bytes?.length) {
    announce("请先导入一个 DOCX 模板。")
    return
  }

  const title = state.title || "实验报告"
  try {
    if (runtime.lastComputed) {
      renderDocument(runtime.lastComputed, false)
    }
    await typesetDocumentMath()
    const blob = await buildTemplateDocxBlob(title, runtime.docxTemplate)
    const templateName = runtime.docxTemplate.name.replace(/\.docx$/i, "")
    downloadBlob(`${safeFileName(templateName || title)}_filled.docx`, blob)
    announce(`已按模板导出 DOCX：${runtime.docxTemplate.name}`)
  } catch (error) {
    console.error(error)
    announce("模板 DOCX 导出失败，请检查模板占位符或文件格式。")
  }
}

async function buildDocxBlob(title) {
  const escapedTitle = escapeXmlText(title)
  const escapedApplication = escapeXmlText("Physics Lab Workbench")
  const createdAt = new Date().toISOString()
  const previewContainer = getDocxPreviewContainer()
  const docxContext = createDocxBuildContext()
  const bodyXml = await convertPreviewContainerToDocxBody(previewContainer, docxContext)
  const relationshipXml = docxContext.relationships.map((relationship) => `
  <Relationship Id="${relationship.id}" Type="${relationship.type}" Target="${relationship.target}"/>`).join("")
  const files = [
    {
      name: "[Content_Types].xml",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`,
    },
    {
      name: "_rels/.rels",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`,
    },
    {
      name: "docProps/core.xml",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escapedTitle}</dc:title>
  <dc:creator>${escapedApplication}</dc:creator>
  <cp:lastModifiedBy>${escapedApplication}</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">${createdAt}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${createdAt}</dcterms:modified>
</cp:coreProperties>`,
    },
    {
      name: "docProps/app.xml",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>${escapedApplication}</Application>
</Properties>`,
    },
    {
      name: "word/document.xml",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyXml}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`,
    },
    {
      name: "word/_rels/document.xml.rels",
      content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${relationshipXml}
</Relationships>`,
    },
    ...docxContext.mediaFiles,
  ]

  return buildStoredZipBlob(
    files,
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )
}

function createDocxBuildContext() {
  return {
    relationships: [],
    mediaFiles: [],
    nextRelationshipId: 1,
    nextImageIndex: 1,
    nextDrawingId: 1,
  }
}

async function buildTemplateDocxBlob(title, template) {
  const entries = await parseZipEntries(template.bytes)
  const documentEntry = entries.get("word/document.xml")
  if (!documentEntry) {
    throw new Error("Template docx is missing word/document.xml")
  }

  const docxContext = createDocxBuildContext()
  initializeTemplateDocxContext(docxContext, entries)
  const templateTokens = buildTemplateMappingTokens()
  const templateParts = Array.from(entries.keys()).filter(isTemplateWordTextPart)

  for (const partName of templateParts) {
    const partXml = decodeUtf8(entries.get(partName).data)
    const filledXml = await applyTemplateMappingToWordXml(
      partXml,
      templateTokens,
      docxContext,
      { allowBlockAssets: partName === "word/document.xml" },
    )
    entries.set(partName, { name: partName, data: encodeUtf8(filledXml) })
  }

  const relsPath = "word/_rels/document.xml.rels"
  const existingRels = entries.has(relsPath) ? decodeUtf8(entries.get(relsPath).data) : createEmptyRelationshipsXml()
  const mergedRels = mergeRelationshipXml(existingRels, docxContext.relationships)
  entries.set(relsPath, { name: relsPath, data: encodeUtf8(mergedRels) })

  ensureContentTypesHasPng(entries)
  updateCoreDocPropsTitle(entries, title)

  docxContext.mediaFiles.forEach((file) => {
    entries.set(file.name, { name: file.name, data: toUint8Array(file.content) })
  })

  return buildStoredZipBlob(
    Array.from(entries.values()).map((entry) => ({ name: entry.name, content: entry.data ?? entry.content })),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )
}

function buildTemplateMappingTokens() {
  const computed = runtime.lastComputed || computeAll()
  return {
    ...buildDocumentTokens(computed),
    "doc.title": state.title || "实验报告",
  }
}

async function convertHtmlPreviewToDocxBody(previewHtml, context) {
  const parser = new DOMParser()
  const parsed = parser.parseFromString(`<!DOCTYPE html><html><body>${previewHtml}</body></html>`, "text/html")
  const blocks = await convertContainerToWordBlocks(parsed.body, context)
  return blocks.join("") || buildWordParagraph([buildWordRun(" ")])
}

function getDocxPreviewContainer() {
  return getPreparedPreviewNode()
}

async function convertPreviewContainerToDocxBody(container, context) {
  const blocks = await convertContainerToWordBlocks(container, context)
  return blocks.join("") || buildWordParagraph([buildWordRun(" ")])
}

function isTemplateWordTextPart(partName) {
  return /^word\/(?:document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i.test(partName)
}

async function applyTemplateMappingToWordXml(xmlText, tokens, context, options = {}) {
  const parser = new DOMParser()
  const xmlDoc = parser.parseFromString(xmlText, "application/xml")
  const root = xmlDoc.documentElement

  ensureTemplateDocumentNamespaces(root)

  const paragraphs = Array.from(xmlDoc.getElementsByTagNameNS(WORD_ML_NS, "p"))
  for (const paragraph of paragraphs) {
    const paragraphText = collectWordParagraphText(paragraph)
    if (!paragraphText.includes("{{")) {
      continue
    }

    const trimmedText = paragraphText.trim()
    const blockMatch = trimmedText.match(/^\{\{\s*([^}]+)\s*\}\}$/)

    if (blockMatch) {
      const blockXml = await resolveTemplatePlaceholderAsBlocks(blockMatch[1].trim(), context, tokens, options)
      if (blockXml) {
        replaceXmlNodeWithWordXml(paragraph, blockXml)
        continue
      }
    }

    const paragraphXml = await rebuildTemplateParagraphXml(paragraph, paragraphText, tokens, context, options)
    replaceXmlNodeWithWordXml(paragraph, paragraphXml)
  }

  return new XMLSerializer().serializeToString(xmlDoc)
}

function ensureTemplateDocumentNamespaces(root) {
  if (!(root instanceof Element)) return

  if (!root.getAttribute("xmlns:w")) root.setAttribute("xmlns:w", WORD_ML_NS)
  if (!root.getAttribute("xmlns:r")) root.setAttribute("xmlns:r", REL_NS)
  if (!root.getAttribute("xmlns:m")) root.setAttribute("xmlns:m", OMML_NS)
  if (!root.getAttribute("xmlns:wp")) root.setAttribute("xmlns:wp", DRAWING_NS)
  if (!root.getAttribute("xmlns:a")) root.setAttribute("xmlns:a", DRAWING_MAIN_NS)
  if (!root.getAttribute("xmlns:pic")) root.setAttribute("xmlns:pic", PIC_NS)
}

function collectWordParagraphText(paragraph) {
  const textNodes = Array.from(paragraph.getElementsByTagNameNS(WORD_ML_NS, "t"))
  return textNodes.map((node) => node.textContent || "").join("")
}

async function resolveTemplatePlaceholderAsBlocks(key, context, tokens, options = {}) {
  if (options.allowBlockAssets === false) {
    return ""
  }

  if (key === "doc.body") {
    return convertPreviewContainerToDocxBody(getPreparedPreviewNode(), context)
  }

  if (key === "plot.current") {
    return convertHtmlSnippetToDocxBlocks(buildDocumentPlotMarkup(), context)
  }

  const asset = findDocumentAssetByToken(key)
  if (asset?.type === "plot") {
    return convertHtmlSnippetToDocxBlocks(buildDocumentPlotMarkup(asset.svg, asset.title), context)
  }

  if (key === "table.data") {
    return convertMarkdownSnippetToDocxBlocks(buildDataTableMarkdown(), context)
  }

  if (key === "table.summary") {
    return convertMarkdownSnippetToDocxBlocks(buildSummaryTableMarkdown(runtime.lastComputed?.columns || []), context)
  }

  if (asset?.type === "table") {
    return convertMarkdownSnippetToDocxBlocks(asset.markdown || "", context)
  }

  if (Object.prototype.hasOwnProperty.call(tokens, key) && isTemplateBlockToken(key, tokens[key])) {
    return resolveTemplatePlaceholderAsBlocks(String(tokens[key]).match(/^\[\[asset:([^\]]+)\]\]$/)?.[1] || "", context, tokens)
  }

  return ""
}

function isTemplateBlockToken(key, value) {
  return key === "plot.current"
    || key === "table.data"
    || key === "table.summary"
    || isDocumentAssetToken(key)
    || /^\[\[asset:[^\]]+\]\]$/.test(String(value || ""))
}

async function convertMarkdownSnippetToDocxBlocks(markdown, context) {
  const host = document.createElement("article")
  host.innerHTML = renderMarkdown(markdown)
  sanitizeExportPreviewNode(host)
  return convertContainerToWordBlocks(host, context).then((blocks) => blocks.join(""))
}

async function convertHtmlSnippetToDocxBlocks(html, context) {
  const host = document.createElement("article")
  host.innerHTML = html
  sanitizeExportPreviewNode(host)
  return convertContainerToWordBlocks(host, context).then((blocks) => blocks.join(""))
}

async function rebuildTemplateParagraphXml(paragraph, paragraphText, tokens, context, options = {}) {
  const pPr = paragraph.getElementsByTagNameNS(WORD_ML_NS, "pPr")[0]
  const paragraphPropertiesXml = pPr ? new XMLSerializer().serializeToString(pPr) : ""
  const parts = []
  let cursor = 0
  const regex = /\{\{\s*([^}]+)\s*\}\}/g
  let match = regex.exec(paragraphText)

  while (match) {
    if (match.index > cursor) {
      parts.push(buildWordRun(paragraphText.slice(cursor, match.index)))
    }

    const key = match[1].trim()
    const inlineXml = await resolveTemplatePlaceholderAsInline(key, tokens, context, options)
    parts.push(inlineXml)
    cursor = match.index + match[0].length
    match = regex.exec(paragraphText)
  }

  if (cursor < paragraphText.length) {
    parts.push(buildWordRun(paragraphText.slice(cursor)))
  }

  return buildWordParagraph(parts, { paragraphPropertiesXml })
}

async function resolveTemplatePlaceholderAsInline(key, tokens, context, options = {}) {
  if (key === "doc.body") {
    return options.allowBlockAssets === false
      ? buildWordRun("[文档主体请放在正文中的独立段落：{{doc.body}}]")
      : buildWordRun("[文档主体请单独占一行放置 {{doc.body}}]")
  }

  if (options.allowBlockAssets === false && isTemplateBlockToken(key, tokens[key])) {
    return buildWordRun(`[块级内容需放正文:${key}]`)
  }

  const blockXml = await resolveTemplatePlaceholderAsBlocks(key, context, tokens, options)
  if (blockXml) {
    return buildWordRun(`[块级内容:${key}]`)
  }

  const value = Object.prototype.hasOwnProperty.call(tokens, key)
    ? tokens[key]
    : `[[未定义变量:${key}]]`
  return buildWordRun(String(value))
}

function replaceXmlNodeWithWordXml(targetNode, xmlString) {
  const parent = targetNode.parentNode
  if (!parent) return

  const parser = new DOMParser()
  const wrapper = parser.parseFromString(
    `<root xmlns:w="${WORD_ML_NS}" xmlns:r="${REL_NS}" xmlns:m="${OMML_NS}" xmlns:wp="${DRAWING_NS}" xmlns:a="${DRAWING_MAIN_NS}" xmlns:pic="${PIC_NS}">${xmlString}</root>`,
    "application/xml",
  )
  const nodes = Array.from(wrapper.documentElement.childNodes)
  nodes.forEach((node) => {
    parent.insertBefore(targetNode.ownerDocument.importNode(node, true), targetNode)
  })
  parent.removeChild(targetNode)
}

function createEmptyRelationshipsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
}

function mergeRelationshipXml(existingXml, relationships) {
  if (!relationships.length) return existingXml

  const parser = new DOMParser()
  const xmlDoc = parser.parseFromString(existingXml, "application/xml")
  const root = xmlDoc.documentElement
  const existingIds = new Set(Array.from(root.getElementsByTagName("Relationship")).map((node) => node.getAttribute("Id")))

  relationships.forEach((relationship) => {
    if (existingIds.has(relationship.id)) return
    const node = xmlDoc.createElementNS("http://schemas.openxmlformats.org/package/2006/relationships", "Relationship")
    node.setAttribute("Id", relationship.id)
    node.setAttribute("Type", relationship.type)
    node.setAttribute("Target", relationship.target)
    root.appendChild(node)
  })

  return new XMLSerializer().serializeToString(xmlDoc)
}

function ensureContentTypesHasPng(entries) {
  const contentTypesEntry = entries.get("[Content_Types].xml")
  if (!contentTypesEntry) return

  const xml = decodeUtf8(contentTypesEntry.data)
  if (/Extension="png"/i.test(xml)) return
  const updated = xml.replace(
    /<\/Types>\s*$/i,
    '  <Default Extension="png" ContentType="image/png"/>\n</Types>',
  )
  entries.set("[Content_Types].xml", { name: "[Content_Types].xml", data: encodeUtf8(updated) })
}

function updateCoreDocPropsTitle(entries, title) {
  const coreEntry = entries.get("docProps/core.xml")
  if (!coreEntry) return

  const parser = new DOMParser()
  const xmlDoc = parser.parseFromString(decodeUtf8(coreEntry.data), "application/xml")
  const titleNode = xmlDoc.getElementsByTagName("dc:title")[0]
  if (titleNode) {
    titleNode.textContent = title
  }
  const modifiedNode = xmlDoc.getElementsByTagName("dcterms:modified")[0]
  if (modifiedNode) {
    modifiedNode.textContent = new Date().toISOString()
  }
  entries.set("docProps/core.xml", { name: "docProps/core.xml", data: encodeUtf8(new XMLSerializer().serializeToString(xmlDoc)) })
}

async function convertContainerToWordBlocks(container, context) {
  const blocks = []

  for (const child of Array.from(container.childNodes)) {
    const converted = await convertBlockNodeToWordXml(child, context)
    if (Array.isArray(converted)) {
      blocks.push(...converted.filter(Boolean))
    } else if (converted) {
      blocks.push(converted)
    }
  }

  return blocks
}

async function convertBlockNodeToWordXml(node, context) {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = String(node.textContent || "").trim()
    return text ? buildWordParagraph([buildWordRun(text)]) : ""
  }

  if (node.nodeType !== Node.ELEMENT_NODE) {
    return ""
  }

  const element = node
  const tagName = element.tagName.toUpperCase()

  if (tagName === "H1") {
    return convertInlineElementToWordParagraph(element, context, { align: "left", spacingBefore: 200, spacingAfter: 160 }, { bold: true, size: 34 })
  }

  if (tagName === "H2") {
    return convertInlineElementToWordParagraph(element, context, { align: "left", spacingBefore: 180, spacingAfter: 120 }, { bold: true, size: 28 })
  }

  if (tagName === "H3") {
    return convertInlineElementToWordParagraph(element, context, { align: "left", spacingBefore: 140, spacingAfter: 100 }, { bold: true, size: 24 })
  }

  if (tagName === "P") {
    return convertInlineElementToWordParagraph(element, context, { spacingAfter: 120 })
  }

  if (tagName === "BLOCKQUOTE") {
    return convertInlineElementToWordParagraph(
      element,
      context,
      { spacingAfter: 120, indentLeft: 420 },
      { italic: true, color: "617082" },
    )
  }

  if (tagName === "PRE") {
    return buildWordParagraph(
      [buildWordRun(element.textContent || " ", { code: true, size: 21 })],
      { spacingAfter: 120, indentLeft: 240, shading: "F3EFE3" },
    )
  }

  if (tagName === "UL" || tagName === "OL") {
    return convertListToWordXml(element, context, tagName === "OL")
  }

  if (tagName === "TABLE") {
    return convertTableToWordXml(element, context)
  }

  if (tagName === "FIGURE") {
    return convertFigureToWordXml(element, context)
  }

  if (tagName === "DIV" && element.classList.contains("latex-block")) {
    return convertLatexBlockToWordXml(element, context)
  }

  if (tagName === "DIV" && element.classList.contains("doc-asset-placeholder")) {
    return buildWordParagraph(
      [buildWordRun(element.textContent || "", { italic: true, color: "617082" })],
      { spacingAfter: 120 },
    )
  }

  if (tagName === "IMG" || tagName === "SVG") {
    return convertVisualNodeToWordXml(element, context)
  }

  return convertContainerToWordBlocks(element, context)
}

async function convertInlineElementToWordParagraph(element, context, paragraphOptions = {}, textStyle = {}) {
  const runs = await convertInlineNodesToWordRuns(Array.from(element.childNodes), context, textStyle)
  return buildWordParagraph(runs, paragraphOptions)
}

async function convertInlineNodesToWordRuns(nodes, context, textStyle = {}) {
  const runs = []

  for (const node of nodes) {
    const converted = await convertInlineNodeToWordRuns(node, context, textStyle)
    if (Array.isArray(converted)) {
      runs.push(...converted.filter(Boolean))
    } else if (converted) {
      runs.push(converted)
    }
  }

  return runs
}

async function convertInlineNodeToWordRuns(node, context, textStyle = {}) {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = normalizeInlineText(node.textContent || "")
    return text ? [buildWordRun(text, textStyle)] : []
  }

  if (node.nodeType !== Node.ELEMENT_NODE) {
    return []
  }

  const element = node
  const tagName = element.tagName.toUpperCase()

  if (tagName === "BR") {
    return ['<w:r><w:br/></w:r>']
  }

  if (tagName === "STRONG" || tagName === "B") {
    return convertInlineNodesToWordRuns(Array.from(element.childNodes), context, { ...textStyle, bold: true })
  }

  if (tagName === "EM" || tagName === "I") {
    return convertInlineNodesToWordRuns(Array.from(element.childNodes), context, { ...textStyle, italic: true })
  }

  if (tagName === "CODE") {
    return convertInlineNodesToWordRuns(Array.from(element.childNodes), context, { ...textStyle, code: true, size: textStyle.size || 21 })
  }

  if (tagName === "A") {
    const href = element.getAttribute("href") || ""
    const runs = await convertInlineNodesToWordRuns(Array.from(element.childNodes), context, {
      ...textStyle,
      color: "0563C1",
      underline: true,
    })
    if (href) {
      runs.push(buildWordRun(` (${href})`, { color: "617082", size: 20 }))
    }
    return runs
  }

  if (tagName === "SPAN" && element.classList.contains("latex-inline")) {
    return convertLatexInlineToWordRuns(element, context, textStyle)
  }

  if (tagName === "MJX-CONTAINER") {
    return []
  }

  if (tagName === "IMG" || tagName === "SVG") {
    const image = await registerDocxImageFromNode(element, context)
    return image ? [buildWordImageRun(image, context)] : []
  }

  return convertInlineNodesToWordRuns(Array.from(element.childNodes), context, textStyle)
}

async function convertListToWordXml(listElement, context, ordered) {
  const items = []

  Array.from(listElement.children).forEach((child) => {
    if (child.tagName?.toUpperCase() === "LI") {
      items.push(child)
    }
  })

  const paragraphs = []

  for (let index = 0; index < items.length; index += 1) {
    const prefix = ordered ? `${index + 1}. ` : "• "
    const runs = await convertInlineNodesToWordRuns(Array.from(items[index].childNodes), context)
    paragraphs.push(buildWordParagraph(
      [buildWordRun(prefix), ...runs],
      { spacingAfter: 80, indentLeft: 420, hanging: 260 },
    ))
  }

  return paragraphs
}

async function convertTableToWordXml(tableElement, context) {
  const rowElements = Array.from(tableElement.querySelectorAll("tr"))
  if (!rowElements.length) {
    return ""
  }

  const columnCount = Math.max(
    1,
    ...rowElements.map((row) => Array.from(row.children).filter((cell) => ["TH", "TD"].includes(cell.tagName.toUpperCase())).length),
  )
  const cellWidth = Math.floor(DOCX_CONTENT_WIDTH_DXA / columnCount)
  const gridXml = Array.from({ length: columnCount }, () => `<w:gridCol w:w="${cellWidth}"/>`).join("")
  const rowsXml = []

  for (let rowIndex = 0; rowIndex < rowElements.length; rowIndex += 1) {
    const rowElement = rowElements[rowIndex]
    const cells = Array.from(rowElement.children).filter((cell) => ["TH", "TD"].includes(cell.tagName.toUpperCase()))
    const isHeaderRow = rowIndex === 0 || cells.every((cell) => cell.tagName.toUpperCase() === "TH")
    const cellsXml = []

    for (let cellIndex = 0; cellIndex < columnCount; cellIndex += 1) {
      const cell = cells[cellIndex]
      const runs = cell
        ? await convertInlineNodesToWordRuns(Array.from(cell.childNodes), context, isHeaderRow ? { bold: true } : {})
        : [buildWordRun("")]
      const paragraphXml = buildWordParagraph(runs, { spacingAfter: 0 })
      const shading = isHeaderRow ? '<w:shd w:fill="EDF3F6"/>' : ""
      cellsXml.push(`
        <w:tc>
          <w:tcPr>
            <w:tcW w:w="${cellWidth}" w:type="dxa"/>
            ${shading}
          </w:tcPr>
          ${paragraphXml}
        </w:tc>
      `)
    }

    rowsXml.push(`<w:tr>${cellsXml.join("")}</w:tr>`)
  }

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="${DOCX_CONTENT_WIDTH_DXA}" w:type="dxa"/>
        <w:jc w:val="center"/>
        <w:tblLayout w:type="fixed"/>
        <w:tblCellMar>
          <w:top w:w="72" w:type="dxa"/>
          <w:left w:w="96" w:type="dxa"/>
          <w:bottom w:w="72" w:type="dxa"/>
          <w:right w:w="96" w:type="dxa"/>
        </w:tblCellMar>
        <w:tblBorders>
          <w:top w:val="single" w:sz="8" w:space="0" w:color="C9CFD6"/>
          <w:left w:val="single" w:sz="8" w:space="0" w:color="C9CFD6"/>
          <w:bottom w:val="single" w:sz="8" w:space="0" w:color="C9CFD6"/>
          <w:right w:val="single" w:sz="8" w:space="0" w:color="C9CFD6"/>
          <w:insideH w:val="single" w:sz="6" w:space="0" w:color="D6DCE4"/>
          <w:insideV w:val="single" w:sz="6" w:space="0" w:color="D6DCE4"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>${gridXml}</w:tblGrid>
      ${rowsXml.join("")}
    </w:tbl>
  `
}

async function convertFigureToWordXml(figureElement, context) {
  const imageElement = figureElement.querySelector("svg, img")
  const blocks = []

  if (imageElement) {
    const imageParagraph = await convertVisualNodeToWordXml(imageElement, context)
    if (imageParagraph) {
      blocks.push(imageParagraph)
    }
  }

  const caption = figureElement.querySelector("figcaption")?.textContent?.trim()
  if (caption) {
    blocks.push(buildWordParagraph(
      [buildWordRun(caption, { italic: true, color: "617082", size: 20 })],
      { align: "center", spacingAfter: 120 },
    ))
  }

  return blocks
}

async function convertVisualNodeToWordXml(element, context) {
  const image = await registerDocxImageFromNode(element, context)
  if (!image) {
    return ""
  }

  return buildWordParagraph(
    [buildWordImageRun(image, context)],
    { align: "center", spacingAfter: 120 },
  )
}

async function convertLatexBlockToWordXml(element, context) {
  const omml = await buildOmmlMathXml(extractFormulaSource(element), true)
  if (omml) {
    return buildWordParagraph([omml], { align: "center", spacingAfter: 120 })
  }

  const mathSvg = findFormulaSvgElement(element)
  if (mathSvg) {
    return convertVisualNodeToWordXml(mathSvg, context)
  }

  return buildWordParagraph(
    [buildWordRun(extractFormulaSource(element), { italic: true })],
    { align: "center", spacingAfter: 120 },
  )
}

async function convertLatexInlineToWordRuns(element, context, textStyle = {}) {
  const omml = await buildOmmlMathXml(extractFormulaSource(element), false)
  if (omml) {
    return [omml]
  }

  const mathSvg = findFormulaSvgElement(element)
  if (mathSvg) {
    const image = await registerDocxImageFromNode(mathSvg, context)
    return image ? [buildWordImageRun(image, context, { maxWidthPx: 240 })] : []
  }

  return [buildWordRun(extractFormulaSource(element), { ...textStyle, italic: true })]
}

function findFormulaSvgElement(element) {
  if (!(element instanceof Element)) return null
  const directSvg = element.matches("svg") ? element : null
  return directSvg || element.querySelector("mjx-container[jax=\"SVG\"] svg, mjx-container svg, svg")
}

function extractFormulaSource(element) {
  if (!(element instanceof Element)) {
    return ""
  }
  return element.getAttribute("data-latex-source") || element.textContent || ""
}

function initializeTemplateDocxContext(context, entries) {
  const relEntry = entries.get("word/_rels/document.xml.rels")
  if (relEntry) {
    context.nextRelationshipId = Math.max(context.nextRelationshipId, getNextDocxRelationshipId(decodeUtf8(relEntry.data)))
  }

  context.nextImageIndex = Math.max(context.nextImageIndex, getNextDocxImageIndex(entries))
  context.nextDrawingId = Math.max(context.nextDrawingId, getNextDocxDrawingId(entries))
}

function getNextDocxRelationshipId(xmlText) {
  let maxId = 0
  const matches = String(xmlText || "").matchAll(/\bId="rId(\d+)"/g)
  for (const match of matches) {
    maxId = Math.max(maxId, Number(match[1]) || 0)
  }
  return maxId + 1
}

function getNextDocxImageIndex(entries) {
  let maxIndex = 0
  entries.forEach((entry) => {
    const match = entry.name.match(/^word\/media\/image(\d+)\.[^.]+$/i)
    if (match) {
      maxIndex = Math.max(maxIndex, Number(match[1]) || 0)
    }
  })
  return maxIndex + 1
}

function getNextDocxDrawingId(entries) {
  let maxId = 0
  entries.forEach((entry) => {
    if (!/^word\/(?:document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml$/i.test(entry.name)) {
      return
    }

    const matches = decodeUtf8(entry.data).matchAll(/\bwp:docPr\b[^>]*\bid="(\d+)"/g)
    for (const match of matches) {
      maxId = Math.max(maxId, Number(match[1]) || 0)
    }
  })
  return maxId + 1
}

async function buildOmmlMathXml(source, displayMode) {
  const innerXml = await getOmmlInnerXmlFromLatex(source)
  if (!innerXml) {
    return ""
  }

  return displayMode
    ? `<m:oMathPara><m:oMath>${innerXml}</m:oMath></m:oMathPara>`
    : `<m:oMath>${innerXml}</m:oMath>`
}

async function getOmmlInnerXmlFromLatex(source) {
  const normalizedSource = normalizeLatexSourceForMathJax(source)
  if (!normalizedSource) {
    return ""
  }

  if (runtime.ommlCache.has(normalizedSource)) {
    return runtime.ommlCache.get(normalizedSource)
  }

  const mathMlElement = await renderLatexSourceToMathMl(normalizedSource)
  const innerXml = mathMlElement ? convertMathMlNodeToOmml(mathMlElement) : ""
  if (innerXml) {
    runtime.ommlCache.set(normalizedSource, innerXml)
  }

  return innerXml
}

function normalizeLatexSourceForMathJax(source) {
  const text = String(source || "").trim()
  if (!text) {
    return ""
  }

  if ((text.startsWith("\\(") && text.endsWith("\\)")) || (text.startsWith("\\[") && text.endsWith("\\]"))) {
    return text
  }

  if (text.startsWith("$$") && text.endsWith("$$")) {
    return `\\[${text.slice(2, -2).trim()}\\]`
  }

  if (text.startsWith("$") && text.endsWith("$")) {
    return `\\(${text.slice(1, -1).trim()}\\)`
  }

  return /[\r\n]/.test(text) ? `\\[${text}\\]` : `\\(${text}\\)`
}

async function renderLatexSourceToMathMl(source) {
  if (!window.MathJax?.typesetPromise) {
    return null
  }

  const host = document.createElement("div")
  host.setAttribute("aria-hidden", "true")
  host.style.position = "fixed"
  host.style.left = "-99999px"
  host.style.top = "0"
  host.style.width = "0"
  host.style.height = "0"
  host.style.opacity = "0"
  host.style.overflow = "hidden"
  host.style.pointerEvents = "none"
  host.textContent = source
  document.body.append(host)

  try {
    window.MathJax.typesetClear?.([host])
    await window.MathJax.typesetPromise([host])
    const mathElement = host.querySelector("mjx-assistive-mml math, math")
    return mathElement ? mathElement.cloneNode(true) : null
  } catch (error) {
    console.error("Failed to convert LaTeX to MathML", error)
    return null
  } finally {
    host.remove()
  }
}

function convertMathMlNodeToOmml(node) {
  if (!node) {
    return ""
  }

  if (node.nodeType === Node.TEXT_NODE) {
    return buildOmmlTextRun(normalizeMathText(node.textContent || ""))
  }

  if (node.nodeType !== Node.ELEMENT_NODE) {
    return ""
  }

  const element = node
  const tagName = element.localName.toLowerCase()

  if (tagName === "math" || tagName === "mrow" || tagName === "mstyle" || tagName === "mpadded" || tagName === "mphantom") {
    return convertMathMlChildrenToOmml(element)
  }

  if (tagName === "semantics") {
    const primaryNode = Array.from(element.children).find((child) => !["annotation", "annotation-xml"].includes(child.localName.toLowerCase()))
    return primaryNode ? convertMathMlNodeToOmml(primaryNode) : ""
  }

  if (tagName === "mi" || tagName === "mn" || tagName === "mtext" || tagName === "ms") {
    return buildOmmlTextRun(normalizeMathText(element.textContent || ""))
  }

  if (tagName === "mo") {
    return buildOmmlTextRun(normalizeMathOperatorText(element.textContent || ""))
  }

  if (tagName === "mspace") {
    return buildOmmlTextRun(" ")
  }

  if (tagName === "mfrac") {
    const [numerator, denominator] = Array.from(element.children)
    return `
      <m:f>
        <m:num>${ensureOmmlArgument(convertMathMlNodeToOmml(numerator))}</m:num>
        <m:den>${ensureOmmlArgument(convertMathMlNodeToOmml(denominator))}</m:den>
      </m:f>
    `
  }

  if (tagName === "msqrt") {
    return `
      <m:rad>
        <m:radPr><m:degHide m:val="1"/></m:radPr>
        <m:e>${ensureOmmlArgument(convertMathMlChildrenToOmml(element))}</m:e>
      </m:rad>
    `
  }

  if (tagName === "mroot") {
    const [base, degree] = Array.from(element.children)
    return `
      <m:rad>
        <m:deg>${ensureOmmlArgument(convertMathMlNodeToOmml(degree))}</m:deg>
        <m:e>${ensureOmmlArgument(convertMathMlNodeToOmml(base))}</m:e>
      </m:rad>
    `
  }

  if (tagName === "msup") {
    const [base, superscript] = Array.from(element.children)
    return buildOmmlScriptObject("m:sSup", "m:sup", base, superscript)
  }

  if (tagName === "msub") {
    const [base, subscript] = Array.from(element.children)
    return buildOmmlScriptObject("m:sSub", "m:sub", base, subscript)
  }

  if (tagName === "msubsup") {
    const [base, subscript, superscript] = Array.from(element.children)
    return `
      <m:sSubSup>
        <m:e>${ensureOmmlArgument(convertMathMlNodeToOmml(base))}</m:e>
        <m:sub>${ensureOmmlArgument(convertMathMlNodeToOmml(subscript))}</m:sub>
        <m:sup>${ensureOmmlArgument(convertMathMlNodeToOmml(superscript))}</m:sup>
      </m:sSubSup>
    `
  }

  if (tagName === "mover") {
    const [base, accent] = Array.from(element.children)
    return convertMathMlOverUnderToOmml("over", base, accent, element)
  }

  if (tagName === "munder") {
    const [base, accent] = Array.from(element.children)
    return convertMathMlOverUnderToOmml("under", base, accent, element)
  }

  if (tagName === "munderover") {
    const [base, under, over] = Array.from(element.children)
    return `
      <m:sSubSup>
        <m:e>${ensureOmmlArgument(convertMathMlNodeToOmml(base))}</m:e>
        <m:sub>${ensureOmmlArgument(convertMathMlNodeToOmml(under))}</m:sub>
        <m:sup>${ensureOmmlArgument(convertMathMlNodeToOmml(over))}</m:sup>
      </m:sSubSup>
    `
  }

  if (tagName === "mfenced") {
    return convertMathMlFencedToOmml(element)
  }

  if (tagName === "mtable") {
    return convertMathMlTableToOmml(element)
  }

  if (tagName === "mmultiscripts") {
    return convertMathMlChildrenToOmml(element)
  }

  if (tagName === "none") {
    return ""
  }

  return convertMathMlChildrenToOmml(element)
}

function convertMathMlChildrenToOmml(parent) {
  return Array.from(parent.childNodes)
    .map((child) => convertMathMlNodeToOmml(child))
    .filter(Boolean)
    .join("")
}

function buildOmmlTextRun(text) {
  const normalized = normalizeMathText(text)
  if (!normalized) {
    return ""
  }

  return `<m:r><m:t>${escapeXmlText(normalized)}</m:t></m:r>`
}

function normalizeMathText(text) {
  return String(text || "")
    .replace(/[\u2061-\u2064\ufeff]/g, "")
    .replace(/\s+/g, " ")
    .trim()
}

function normalizeMathOperatorText(text) {
  const normalized = normalizeMathText(text)
  if (!normalized) {
    return ""
  }

  if (/^[=+\-±∓≈≅≃∝<>≤≥×÷⋅]$/.test(normalized)) {
    return ` ${normalized} `
  }

  return normalized
}

function ensureOmmlArgument(xml) {
  return xml && String(xml).trim() ? xml : '<m:r><m:t> </m:t></m:r>'
}

function buildOmmlScriptObject(containerTag, scriptTag, baseNode, scriptNode) {
  return `
    <${containerTag}>
      <m:e>${ensureOmmlArgument(convertMathMlNodeToOmml(baseNode))}</m:e>
      <${scriptTag}>${ensureOmmlArgument(convertMathMlNodeToOmml(scriptNode))}</${scriptTag}>
    </${containerTag}>
  `
}

function convertMathMlOverUnderToOmml(mode, baseNode, accentNode, sourceElement) {
  const accentText = normalizeMathText(accentNode?.textContent || "")
  const baseXml = ensureOmmlArgument(convertMathMlNodeToOmml(baseNode))
  const accentFlag = sourceElement?.getAttribute(mode === "over" ? "accent" : "accentunder") === "true"

  if (mode === "over" && accentFlag) {
    if (["¯", "‾"].includes(accentText)) {
      return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${baseXml}</m:e></m:bar>`
    }
    if (["_", "ˍ"].includes(accentText)) {
      return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${baseXml}</m:e></m:bar>`
    }

    const accentChar = mapMathAccentCharacter(accentText)
    if (accentChar) {
      return `
        <m:acc>
          <m:accPr><m:chr m:val="${escapeXmlText(accentChar)}"/></m:accPr>
          <m:e>${baseXml}</m:e>
        </m:acc>
      `
    }
  }

  if (mode === "under" && accentFlag && ["_", "ˍ", "¯", "‾"].includes(accentText)) {
    return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${baseXml}</m:e></m:bar>`
  }

  return mode === "over"
    ? buildOmmlScriptObject("m:sSup", "m:sup", baseNode, accentNode)
    : buildOmmlScriptObject("m:sSub", "m:sub", baseNode, accentNode)
}

function mapMathAccentCharacter(text) {
  if (["^", "ˆ", "̂"].includes(text)) return "̂"
  if (["~", "˜", "̃"].includes(text)) return "̃"
  if (["→", "⃗"].includes(text)) return "⃗"
  if (["˙", "̇"].includes(text)) return "̇"
  if (["¨", "̈"].includes(text)) return "̈"
  return ""
}

function convertMathMlFencedToOmml(element) {
  const open = element.getAttribute("open") ?? "("
  const close = element.getAttribute("close") ?? ")"
  const separators = (element.getAttribute("separators") || ",").split("")
  const parts = Array.from(element.children).map((child, index) => {
    const prefix = index > 0 ? buildOmmlTextRun(separators[Math.min(index - 1, separators.length - 1)] || ",") : ""
    return `${prefix}${convertMathMlNodeToOmml(child)}`
  }).join("")

  return `
    <m:d>
      <m:dPr>
        <m:begChr m:val="${escapeXmlText(open)}"/>
        <m:endChr m:val="${escapeXmlText(close)}"/>
      </m:dPr>
      <m:e>${ensureOmmlArgument(parts)}</m:e>
    </m:d>
  `
}

function convertMathMlTableToOmml(element) {
  const rows = Array.from(element.children)
    .filter((child) => ["mtr", "mlabeledtr"].includes(child.localName.toLowerCase()))

  if (!rows.length) {
    return convertMathMlChildrenToOmml(element)
  }

  const rowsXml = rows.map((row) => {
    const cells = Array.from(row.children).filter((child) => child.localName.toLowerCase() === "mtd")
    const cellsXml = cells.map((cell) => `<m:e>${ensureOmmlArgument(convertMathMlChildrenToOmml(cell))}</m:e>`).join("")
    return `<m:mr>${cellsXml}</m:mr>`
  }).join("")

  return `<m:m>${rowsXml}</m:m>`
}

async function registerDocxImageFromNode(element, context) {
  const tagName = element.tagName.toUpperCase()
  const altText = element.getAttribute?.("alt") || element.getAttribute?.("aria-label") || "document-image"

  if (tagName === "SVG") {
    const { widthPx, heightPx } = normalizeDocxSvgSize(element, getSvgPixelSize(element))
    const rasterized = await rasterizeSvgMarkupToPng(serializeSvgElement(element), widthPx, heightPx)
    return registerDocxImageData(rasterized, altText, context)
  }

  if (tagName === "IMG") {
    const src = element.getAttribute("src") || ""
    if (!src) {
      return null
    }
    const rasterized = await rasterizeImageSourceToPng(src)
    return registerDocxImageData(rasterized, altText, context)
  }

  return null
}

function registerDocxImageData(rasterized, altText, context) {
  if (!rasterized?.bytes?.length) {
    return null
  }

  const imageIndex = context.nextImageIndex
  const relId = `rId${context.nextRelationshipId}`
  const fileName = `image${imageIndex}.png`

  context.nextImageIndex += 1
  context.nextRelationshipId += 1
  context.mediaFiles.push({
    name: `word/media/${fileName}`,
    content: rasterized.bytes,
  })
  context.relationships.push({
    id: relId,
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
    target: `media/${fileName}`,
  })

  return {
    relId,
    widthPx: rasterized.widthPx,
    heightPx: rasterized.heightPx,
    altText,
  }
}

function normalizeDocxSvgSize(element, size) {
  const widthPx = Math.max(1, size.widthPx || DOCX_MAX_IMAGE_WIDTH_PX)
  const heightPx = Math.max(1, size.heightPx || Math.round(widthPx * 0.6))
  const isFormulaSvg = Boolean(element.closest?.(".latex-inline, .latex-block, mjx-container"))

  if (!isFormulaSvg) {
    return { widthPx, heightPx }
  }

  const minHeightPx = element.closest?.(".latex-block") ? 36 : 22
  if (heightPx >= minHeightPx) {
    return { widthPx, heightPx }
  }

  const scale = minHeightPx / heightPx
  return {
    widthPx: widthPx * scale,
    heightPx: minHeightPx,
  }
}

function buildWordImageRun(image, context, options = {}) {
  const drawingId = context.nextDrawingId
  context.nextDrawingId += 1

  const maxWidthPx = options.maxWidthPx || DOCX_MAX_IMAGE_WIDTH_PX
  const safeWidth = Math.max(1, image.widthPx || maxWidthPx)
  const safeHeight = Math.max(1, image.heightPx || Math.round(safeWidth * 0.6))
  const scale = Math.min(1, maxWidthPx / safeWidth)
  const widthEmu = Math.round(safeWidth * scale * DOCX_EMU_PER_PX)
  const heightEmu = Math.round(safeHeight * scale * DOCX_EMU_PER_PX)
  const description = escapeXmlText(image.altText || `image-${drawingId}`)

  return `
    <w:r>
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0">
          <wp:extent cx="${widthEmu}" cy="${heightEmu}"/>
          <wp:docPr id="${drawingId}" name="Picture ${drawingId}" descr="${description}"/>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic>
                <pic:nvPicPr>
                  <pic:cNvPr id="${drawingId}" name="Picture ${drawingId}" descr="${description}"/>
                  <pic:cNvPicPr/>
                </pic:nvPicPr>
                <pic:blipFill>
                  <a:blip r:embed="${image.relId}"/>
                  <a:stretch><a:fillRect/></a:stretch>
                </pic:blipFill>
                <pic:spPr>
                  <a:xfrm>
                    <a:off x="0" y="0"/>
                    <a:ext cx="${widthEmu}" cy="${heightEmu}"/>
                  </a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                </pic:spPr>
              </pic:pic>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
  `
}

function buildWordParagraph(runs, options = {}) {
  const content = Array.isArray(runs) ? runs.filter(Boolean).join("") : runs
  const paragraphProperties = []
  let paragraphPropertiesXml = String(options.paragraphPropertiesXml || "").trim()

  if (options.align) {
    paragraphProperties.push(`<w:jc w:val="${options.align}"/>`)
  }

  if (options.spacingBefore != null || options.spacingAfter != null) {
    paragraphProperties.push(`<w:spacing w:before="${options.spacingBefore || 0}" w:after="${options.spacingAfter || 0}"/>`)
  }

  if (options.indentLeft != null || options.hanging != null) {
    paragraphProperties.push(`<w:ind w:left="${options.indentLeft || 0}" w:hanging="${options.hanging || 0}"/>`)
  }

  if (options.shading) {
    paragraphProperties.push(`<w:shd w:fill="${options.shading}"/>`)
  }

  if (paragraphProperties.length) {
    if (paragraphPropertiesXml) {
      paragraphPropertiesXml = paragraphPropertiesXml.replace(/<\/w:pPr>\s*$/i, `${paragraphProperties.join("")}</w:pPr>`)
    } else {
      paragraphPropertiesXml = `<w:pPr>${paragraphProperties.join("")}</w:pPr>`
    }
  }

  return `
    <w:p>
      ${paragraphPropertiesXml}
      ${content || buildWordRun(" ")}
    </w:p>
  `
}

function buildWordRun(text, options = {}) {
  const runProperties = buildWordRunProperties(options)
  const segments = String(text ?? "").split("\n")
  let content = ""

  segments.forEach((segment, index) => {
    if (index > 0) {
      content += "<w:br/>"
    }
    content += `<w:t xml:space="preserve">${escapeXmlText(segment)}</w:t>`
  })

  if (!content) {
    content = '<w:t xml:space="preserve"></w:t>'
  }

  return `<w:r>${runProperties}${content}</w:r>`
}

function buildWordRunProperties(options = {}) {
  const properties = []
  const fontName = options.font || "Microsoft YaHei"
  const fontSize = options.size || 24

  properties.push(`<w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}" w:eastAsia="${fontName}" w:cs="${fontName}"/>`)

  if (options.bold) properties.push("<w:b/>")
  if (options.italic) properties.push("<w:i/>")
  if (options.underline) properties.push('<w:u w:val="single"/>')
  if (options.color) properties.push(`<w:color w:val="${String(options.color).replace(/^#/, "")}"/>`)
  properties.push(`<w:sz w:val="${Math.round(fontSize)}"/><w:szCs w:val="${Math.round(fontSize)}"/>`)

  return properties.length ? `<w:rPr>${properties.join("")}</w:rPr>` : ""
}

function normalizeInlineText(text) {
  return String(text || "").replace(/\s+/g, " ")
}

function getSvgPixelSize(svgElement) {
  const viewBox = String(svgElement.getAttribute("viewBox") || "")
    .split(/\s+/)
    .map((value) => Number(value))
    .filter((value) => Number.isFinite(value))
  const widthAttr = parseSvgLength(svgElement.getAttribute("width"))
  const heightAttr = parseSvgLength(svgElement.getAttribute("height"))
  const widthPx = widthAttr || viewBox[2] || PLOT_DIMENSION.width
  const heightPx = heightAttr || viewBox[3] || PLOT_DIMENSION.height
  return { widthPx, heightPx }
}

function parseCssPixels(value) {
  if (!value) return 0
  const parsed = Number.parseFloat(String(value))
  return Number.isFinite(parsed) ? parsed : 0
}

function parseSvgLength(value) {
  if (!value) return 0

  const normalized = String(value).trim()
  const match = normalized.match(/^([+-]?\d*\.?\d+)([a-z%]*)$/i)
  if (!match) {
    return parseCssPixels(normalized)
  }

  const amount = Number.parseFloat(match[1])
  const unit = match[2].toLowerCase()
  if (!Number.isFinite(amount)) {
    return 0
  }

  if (!unit || unit === "px") return amount
  if (unit === "pt") return amount * (96 / 72)
  if (unit === "pc") return amount * 16
  if (unit === "mm") return amount * (96 / 25.4)
  if (unit === "cm") return amount * (96 / 2.54)
  if (unit === "in") return amount * 96
  if (unit === "em") return amount * 16
  if (unit === "ex") return amount * 8

  return amount
}

function serializeSvgElement(svgElement) {
  const clone = svgElement.cloneNode(true)
  if (!clone.getAttribute("xmlns")) {
    clone.setAttribute("xmlns", "http://www.w3.org/2000/svg")
  }
  return new XMLSerializer().serializeToString(clone)
}

async function rasterizeSvgMarkupToPng(svgMarkup, widthPx, heightPx) {
  const svgBlob = new Blob([svgMarkup], { type: "image/svg+xml;charset=utf-8" })
  const url = URL.createObjectURL(svgBlob)

  try {
    const image = await loadImage(url)
    return rasterizeLoadedImageToPng(image, widthPx, heightPx)
  } finally {
    URL.revokeObjectURL(url)
  }
}

async function rasterizeImageSourceToPng(source) {
  const image = await loadImage(source)
  const widthPx = image.naturalWidth || image.width || DOCX_MAX_IMAGE_WIDTH_PX
  const heightPx = image.naturalHeight || image.height || Math.round(widthPx * 0.6)
  return rasterizeLoadedImageToPng(image, widthPx, heightPx)
}

async function rasterizeLoadedImageToPng(image, widthPx, heightPx) {
  const scale = 2
  const canvas = document.createElement("canvas")
  canvas.width = Math.max(1, Math.round(widthPx * scale))
  canvas.height = Math.max(1, Math.round(heightPx * scale))
  const canvasContext = canvas.getContext("2d")

  if (!canvasContext) {
    throw new Error("Canvas 2D context is unavailable.")
  }

  canvasContext.fillStyle = "#ffffff"
  canvasContext.fillRect(0, 0, canvas.width, canvas.height)
  canvasContext.drawImage(image, 0, 0, canvas.width, canvas.height)

  const blob = await new Promise((resolve) => {
    canvas.toBlob(resolve, "image/png")
  })

  if (!blob) {
    throw new Error("Failed to rasterize image as PNG.")
  }

  return {
    bytes: new Uint8Array(await blob.arrayBuffer()),
    widthPx,
    heightPx,
  }
}

function loadImage(source) {
  return new Promise((resolve, reject) => {
    const image = new Image()
    image.onload = () => resolve(image)
    image.onerror = () => reject(new Error(`Failed to load image: ${source}`))
    image.src = source
  })
}

async function parseZipEntries(content) {
  const bytes = toUint8Array(content)
  const endOffset = findZipEndOfCentralDirectory(bytes)
  if (endOffset < 0) {
    throw new Error("Invalid DOCX template: end of central directory was not found.")
  }

  const entryCount = readZipUint16(bytes, endOffset + 10)
  const centralDirectoryOffset = readZipUint32(bytes, endOffset + 16)
  const entries = new Map()
  let cursor = centralDirectoryOffset

  for (let index = 0; index < entryCount; index += 1) {
    if (readZipUint32(bytes, cursor) !== 0x02014b50) {
      throw new Error("Invalid DOCX template: central directory entry is corrupted.")
    }

    const flags = readZipUint16(bytes, cursor + 8)
    const compressionMethod = readZipUint16(bytes, cursor + 10)
    const compressedSize = readZipUint32(bytes, cursor + 20)
    const fileNameLength = readZipUint16(bytes, cursor + 28)
    const extraLength = readZipUint16(bytes, cursor + 30)
    const commentLength = readZipUint16(bytes, cursor + 32)
    const localHeaderOffset = readZipUint32(bytes, cursor + 42)
    const fileNameBytes = bytes.slice(cursor + 46, cursor + 46 + fileNameLength)
    const entryName = decodeZipEntryName(fileNameBytes, flags)

    if (!entryName.endsWith("/")) {
      const dataOffset = getZipLocalDataOffset(bytes, localHeaderOffset)
      const compressedData = bytes.slice(dataOffset, dataOffset + compressedSize)
      const entryData = await inflateZipEntryData(compressedData, compressionMethod)
      entries.set(entryName, {
        name: entryName,
        data: entryData,
      })
    }

    cursor += 46 + fileNameLength + extraLength + commentLength
  }

  return entries
}

function findZipEndOfCentralDirectory(bytes) {
  const minimumOffset = Math.max(0, bytes.length - 22 - 0xffff)
  for (let offset = bytes.length - 22; offset >= minimumOffset; offset -= 1) {
    if (readZipUint32(bytes, offset) === 0x06054b50) {
      return offset
    }
  }
  return -1
}

function getZipLocalDataOffset(bytes, localHeaderOffset) {
  if (readZipUint32(bytes, localHeaderOffset) !== 0x04034b50) {
    throw new Error("Invalid DOCX template: local file header is corrupted.")
  }

  const fileNameLength = readZipUint16(bytes, localHeaderOffset + 26)
  const extraLength = readZipUint16(bytes, localHeaderOffset + 28)
  return localHeaderOffset + 30 + fileNameLength + extraLength
}

async function inflateZipEntryData(bytes, compressionMethod) {
  if (compressionMethod === 0) {
    return bytes
  }

  if (compressionMethod === 8) {
    return decompressDeflateBytes(bytes)
  }

  throw new Error(`Unsupported DOCX template compression method: ${compressionMethod}`)
}

async function decompressDeflateBytes(bytes) {
  if (typeof DecompressionStream !== "function") {
    throw new Error("This browser does not support DOCX template decompression.")
  }

  const attempts = ["deflate-raw", "deflate"]
  let lastError = null

  for (const format of attempts) {
    try {
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream(format))
      return new Uint8Array(await new Response(stream).arrayBuffer())
    } catch (error) {
      lastError = error
    }
  }

  throw lastError || new Error("Failed to decompress DOCX template entry.")
}

function decodeZipEntryName(nameBytes, flags) {
  if (flags & 0x800) {
    return decodeUtf8(nameBytes)
  }
  return decodeLatin1(nameBytes)
}

function decodeLatin1(bytes) {
  return Array.from(bytes, (value) => String.fromCharCode(value)).join("")
}

function readZipUint16(bytes, offset) {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint16(offset, true)
}

function readZipUint32(bytes, offset) {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(offset, true)
}

function buildStoredZipBlob(files, mimeType) {
  const encoder = new TextEncoder()
  const localParts = []
  const centralParts = []
  let offset = 0

  files.forEach((file) => {
    const nameBytes = encoder.encode(file.name)
    const dataBytes = toUint8Array(file.content, encoder)
    const { dosDate, dosTime } = toDosDateTime(new Date())
    const crc = crc32(dataBytes)

    const localHeader = new Uint8Array(30 + nameBytes.length)
    const localView = new DataView(localHeader.buffer)
    localView.setUint32(0, 0x04034b50, true)
    localView.setUint16(4, 20, true)
    localView.setUint16(6, 0, true)
    localView.setUint16(8, 0, true)
    localView.setUint16(10, dosTime, true)
    localView.setUint16(12, dosDate, true)
    localView.setUint32(14, crc, true)
    localView.setUint32(18, dataBytes.length, true)
    localView.setUint32(22, dataBytes.length, true)
    localView.setUint16(26, nameBytes.length, true)
    localView.setUint16(28, 0, true)
    localHeader.set(nameBytes, 30)
    localParts.push(localHeader, dataBytes)

    const centralHeader = new Uint8Array(46 + nameBytes.length)
    const centralView = new DataView(centralHeader.buffer)
    centralView.setUint32(0, 0x02014b50, true)
    centralView.setUint16(4, 20, true)
    centralView.setUint16(6, 20, true)
    centralView.setUint16(8, 0, true)
    centralView.setUint16(10, 0, true)
    centralView.setUint16(12, dosTime, true)
    centralView.setUint16(14, dosDate, true)
    centralView.setUint32(16, crc, true)
    centralView.setUint32(20, dataBytes.length, true)
    centralView.setUint32(24, dataBytes.length, true)
    centralView.setUint16(28, nameBytes.length, true)
    centralView.setUint16(30, 0, true)
    centralView.setUint16(32, 0, true)
    centralView.setUint16(34, 0, true)
    centralView.setUint16(36, 0, true)
    centralView.setUint32(38, 0, true)
    centralView.setUint32(42, offset, true)
    centralHeader.set(nameBytes, 46)
    centralParts.push(centralHeader)

    offset += localHeader.length + dataBytes.length
  })

  const centralSize = sumByteLengths(centralParts)
  const endHeader = new Uint8Array(22)
  const endView = new DataView(endHeader.buffer)
  endView.setUint32(0, 0x06054b50, true)
  endView.setUint16(4, 0, true)
  endView.setUint16(6, 0, true)
  endView.setUint16(8, files.length, true)
  endView.setUint16(10, files.length, true)
  endView.setUint32(12, centralSize, true)
  endView.setUint32(16, offset, true)
  endView.setUint16(20, 0, true)

  return new Blob(
    [...localParts, ...centralParts, endHeader],
    { type: mimeType || "application/octet-stream" },
  )
}

function announce(message) {
  dom.autosaveState.textContent = message
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
}

function escapeAttribute(value) {
  return escapeHtml(value)
}

function escapeXmlText(value) {
  return escapeHtml(value)
}

function safeFileName(value) {
  return String(value).trim().replace(/[^\w\u4e00-\u9fa5-]+/g, "_") || "export"
}

function downloadBlob(filename, blob) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = filename
  document.body.append(anchor)
  anchor.click()
  anchor.remove()
  URL.revokeObjectURL(url)
}

function toUint8Array(content, encoder = new TextEncoder()) {
  if (content instanceof Uint8Array) return content
  return encoder.encode(String(content))
}

function encodeUtf8(content) {
  return new TextEncoder().encode(String(content ?? ""))
}

function decodeUtf8(content) {
  return new TextDecoder("utf-8").decode(content instanceof Uint8Array ? content : toUint8Array(content))
}

function toDosDateTime(date) {
  const year = Math.max(1980, date.getFullYear())
  return {
    dosDate: ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
    dosTime: (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2),
  }
}

function sumByteLengths(chunks) {
  return chunks.reduce((total, chunk) => total + chunk.length, 0)
}

function createCrc32Table() {
  const table = new Uint32Array(256)
  for (let index = 0; index < 256; index += 1) {
    let value = index
    for (let bit = 0; bit < 8; bit += 1) {
      value = (value & 1) ? (0xedb88320 ^ (value >>> 1)) : (value >>> 1)
    }
    table[index] = value >>> 0
  }
  return table
}

function crc32(bytes) {
  let crc = 0xffffffff
  for (let index = 0; index < bytes.length; index += 1) {
    crc = CRC32_TABLE[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8)
  }
  return (crc ^ 0xffffffff) >>> 0
}
