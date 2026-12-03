import './style.css'
import { MAX_ROWS, renderTornado } from './chart'
import { type Analysis, Book, type Cell, columnName, formatNumber, key, pathTo, type Result } from './model'

const SAMPLES = [
  { file: 'startup-runway.xlsx', name: 'Startup runway' },
  { file: 'mortgage.xlsx', name: 'Mortgage' },
  { file: 'dcf-valuation.xlsx', name: 'DCF valuation' },
]

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T

const ui = {
  samples: $('samples'),
  dropzone: $('dropzone'),
  file: $<HTMLInputElement>('file'),
  source: $('source'),
  notice: $('notice'),
  outputLabel: $('output-label'),
  outputAddress: $('output-address'),
  outputValue: $('output-value'),
  outputSelect: $<HTMLSelectElement>('output-select'),
  pct: $<HTMLInputElement>('pct'),
  pctValue: $('pct-value'),
  chart: $('chart'),
  more: $('more'),
  detail: $('detail'),
  tabs: $('tabs'),
  fxAddress: $('fx-address'),
  fxFormula: $('fx-formula'),
  grid: $<HTMLTableElement>('grid'),
  gridWrap: $('grid-wrap'),
}

let book: Book | undefined
let output: Cell | undefined
let analysis: Analysis | undefined
let selected: Result | undefined
let sheet = 0
let path = { cells: new Set<string>(), chain: [] as string[] }

const pct = () => Number(ui.pct.value) / 100

function parseKey(k: string): Cell {
  const [s, row, col] = k.split(':').map(Number)
  return { sheet: s, row, col }
}

function range(cells: Cell[]): string {
  const first = book!.address(cells[0])
  if (cells.length === 1) return first
  const last = cells[cells.length - 1]
  return `${first}:${columnName(last.col)}${last.row + 1}`
}

function formatDriver(r: Result, v: number): string {
  const { driver } = r
  if (driver.kind === 'input') return formatNumber(v, book!.format(driver.cells[0]))
  return driver.text!.endsWith('%') ? `${formatNumber(v * 100)}%` : formatNumber(v)
}

const formatOutput = (v: number) => formatNumber(v, book!.format(output!))

function describe(r: Result) {
  const p = pct()
  const { driver } = r
  const sub = driver.kind === 'constant' ? `hidden in formula · ${range(driver.cells)}` : range(driver.cells)
  const outcome = (v: number | null) => (v === null ? 'formula error' : formatOutput(v))
  const tooltip =
    `${formatDriver(r, driver.base * (1 - p))} → ${outcome(r.low)}, ` + `${formatDriver(r, driver.base * (1 + p))} → ${outcome(r.high)}`
  return { label: driver.label, sub, tooltip }
}

function sameDriver(a: Result, b: Result): boolean {
  return a.driver.kind === b.driver.kind && a.driver.label === b.driver.label && key(a.driver.cells[0]) === key(b.driver.cells[0])
}

function showNotice(message: string, items: string[] = []) {
  ui.notice.hidden = !message
  ui.notice.replaceChildren(message)
  if (items.length) {
    const list = document.createElement('ul')
    for (const item of items) list.append(Object.assign(document.createElement('li'), { textContent: item }))
    ui.notice.append(list)
  }
}

function outputOption(cell: Cell): HTMLOptionElement {
  return Object.assign(document.createElement('option'), { value: key(cell), textContent: `${book!.label(cell)} · ${book!.address(cell)}` })
}

function load(next: Book, source: string) {
  book = next
  ui.source.textContent = source
  const missing = book.unsupportedFunctions()
  showNotice(
    missing.length ? 'This workbook uses functions the calculation engine does not support. Cells that depend on them show an error and cannot be analysed:' : '',
    missing,
  )
  const outputs = book.outputs()
  ui.outputSelect.replaceChildren(
    ...outputs.map(outputOption),
  )
  selected = undefined
  renderTabs()
  if (outputs.length) {
    setOutput(outputs[0])
  } else {
    output = undefined
    analysis = undefined
    path = { cells: new Set(), chain: [] }
    ui.outputLabel.textContent = 'No output found'
    ui.outputAddress.textContent = '–'
    ui.outputValue.textContent = '–'
    ui.more.textContent = ''
    ui.detail.replaceChildren()
    ui.fxAddress.textContent = 'fx'
    ui.fxFormula.textContent = ''
    ui.chart.replaceChildren(Object.assign(document.createElement('p'), { className: 'empty', textContent: 'No formula cells with numeric results were found. Click a cell in the sheet to try one.' }))
    sheet = 0
    renderGrid()
  }
}

function setOutput(cell: Cell) {
  if (!book) return
  output = cell
  if (![...ui.outputSelect.options].some((o) => o.value === key(cell))) {
    ui.outputSelect.prepend(outputOption(cell))
  }
  ui.outputSelect.value = key(cell)
  ui.outputLabel.textContent = book.label(cell)
  ui.outputAddress.textContent = book.address(cell)
  selected = undefined
  sheet = cell.sheet
  analyse()
  renderGrid()
  focusCell(cell)
}

function analyse() {
  if (!book || !output) return
  const previous = selected
  analysis = book.analyse(output, pct())
  ui.outputValue.textContent = formatOutput(analysis.base)
  selected = (previous && analysis.results.find((r) => sameDriver(r, previous))) ?? analysis.results.find((r) => r.swing > 0)
  path = selected ? pathTo(analysis, selected.driver) : { cells: new Set(), chain: [] }
  renderChart()
  renderDetail()
}

function select(result: Result, jump = true) {
  if (!analysis) return
  selected = result
  path = pathTo(analysis, result.driver)
  renderChart()
  renderDetail()
  if (jump && result.driver.cells[0].sheet !== sheet) {
    sheet = result.driver.cells[0].sheet
    renderGrid()
  } else {
    paintGrid()
  }
  if (jump) focusCell(result.driver.cells[0])
}

function renderChart() {
  if (!analysis) return
  renderTornado(ui.chart, analysis, { selected, formatOutput, describe, onSelect: (r) => select(r) })
  const moving = analysis.results.filter((r) => r.swing > 0).length
  const still = analysis.results.length - moving
  const notes = []
  const hidden = moving - MAX_ROWS
  if (hidden > 0) notes.push(hidden === 1 ? '1 more input with a smaller effect is not shown.' : `${hidden} more inputs with smaller effects are not shown.`)
  if (still) notes.push(`${still} input${still === 1 ? '' : 's'} had no effect at this size of nudge.`)
  ui.more.textContent = notes.join(' ')
}

function renderDetail() {
  ui.detail.replaceChildren()
  if (!selected || !book || !analysis) return
  const { driver } = selected
  const p = pct()
  const head = document.createElement('p')
  head.className = 'detail-head'
  head.innerHTML = '<strong></strong> <span class="muted"></span>'
  head.querySelector('strong')!.textContent = driver.label
  head.querySelector('span')!.textContent =
    driver.kind === 'constant' ? `literal ${driver.text} typed inside ${driver.cells.length} formula${driver.cells.length === 1 ? '' : 's'}` : `currently ${formatDriver(selected, driver.base)}`

  const outcome = document.createElement('p')
  const fmt = (v: number | null) => (v === null ? 'a formula error' : formatOutput(v))
  outcome.textContent =
    `At ${formatDriver(selected, driver.base * (1 - p))} the output is ${fmt(selected.low)}; ` +
    `at ${formatDriver(selected, driver.base * (1 + p))} it is ${fmt(selected.high)}.`

  const chain = document.createElement('ol')
  chain.className = 'chain'
  chain.setAttribute('aria-label', 'Formula path from this input to the output')
  for (const k of path.chain) {
    const cell = parseKey(k)
    const item = document.createElement('li')
    const button = Object.assign(document.createElement('button'), { type: 'button', textContent: book.address(cell), title: book.formula(cell) ?? book.display(cell) })
    button.addEventListener('click', () => {
      sheet = cell.sheet
      renderGrid()
      focusCell(cell)
    })
    item.append(button)
    chain.append(item)
  }
  ui.detail.append(head, outcome, chain)
}

function renderTabs() {
  ui.tabs.replaceChildren(
    ...book!.sheets.map((s, i) => {
      const tab = Object.assign(document.createElement('button'), { type: 'button', textContent: s.name, role: 'tab' })
      tab.addEventListener('click', () => {
        sheet = i
        renderGrid()
      })
      return tab
    }),
  )
}

function renderGrid() {
  if (!book) return
  const rows = book.sheets[sheet].rows
  const width = Math.max(0, ...rows.map((r) => r.length))
  const head = document.createElement('thead')
  const headRow = head.insertRow()
  headRow.append(document.createElement('th'))
  for (let c = 0; c < width; c++) headRow.append(Object.assign(document.createElement('th'), { textContent: columnName(c), scope: 'col' }))
  const body = document.createElement('tbody')
  rows.forEach((_, r) => {
    const tr = body.insertRow()
    tr.append(Object.assign(document.createElement('th'), { textContent: String(r + 1), scope: 'row' }))
    for (let c = 0; c < width; c++) {
      const cell = { sheet, row: r, col: c }
      const td = tr.insertCell()
      td.dataset.key = key(cell)
      td.textContent = book!.display(cell)
      if (typeof book!.hf.getCellValue(cell) === 'number') td.classList.add('num')
      if (book!.hf.doesCellHaveFormula(cell)) td.classList.add('formula')
    }
  })
  ui.grid.replaceChildren(head, body)
  paintGrid()
}

function paintGrid() {
  if (!book) return
  const driverCells = new Set(selected?.driver.cells.map(key))
  const inputs = new Set(analysis?.results.flatMap((r) => (r.driver.kind === 'input' ? r.driver.cells.map(key) : [])))
  const out = output ? key(output) : ''
  for (const td of ui.grid.querySelectorAll<HTMLTableCellElement>('td')) {
    const k = td.dataset.key!
    td.classList.toggle('is-output', k === out)
    td.classList.toggle('is-driver', driverCells.has(k))
    td.classList.toggle('is-path', path.cells.has(k) && !driverCells.has(k) && k !== out)
    td.classList.toggle('is-input', inputs.has(k))
  }
  ui.tabs.querySelectorAll('button').forEach((tab, i) => {
    tab.setAttribute('aria-selected', String(i === sheet))
    const touched = [...path.cells, out].some((k) => k.startsWith(`${i}:`))
    tab.classList.toggle('touched', touched)
  })
}

function showFormula(cell: Cell) {
  ui.fxAddress.textContent = book!.address(cell)
  ui.fxFormula.textContent = book!.formula(cell) ?? book!.display(cell)
}

function focusCell(cell: Cell) {
  const td = ui.grid.querySelector<HTMLTableCellElement>(`td[data-key="${key(cell)}"]`)
  if (!td) return
  ui.grid.querySelectorAll('.is-focus').forEach((n) => n.classList.remove('is-focus'))
  td.classList.add('is-focus')
  showFormula(cell)
  const wrap = ui.gridWrap
  const visible = (start: number, size: number, scroll: number, view: number) => start >= scroll && start + size <= scroll + view
  wrap.scrollTo({
    top: visible(td.offsetTop, td.offsetHeight, wrap.scrollTop + 30, wrap.clientHeight - 30) ? wrap.scrollTop : td.offsetTop - wrap.clientHeight / 2,
    left: visible(td.offsetLeft, td.offsetWidth, wrap.scrollLeft + 40, wrap.clientWidth - 40) ? wrap.scrollLeft : td.offsetLeft - 140,
    behavior: 'smooth',
  })
}

ui.grid.addEventListener('click', (e) => {
  const td = (e.target as HTMLElement).closest('td')
  if (!td || !book) return
  const cell = parseKey(td.dataset.key!)
  const hit = analysis?.results.find((r) => r.driver.cells.some((c) => key(c) === td.dataset.key))
  if (hit) {
    select(hit, false)
  } else if (book.isCandidateOutput(cell) && (!output || key(cell) !== key(output))) {
    setOutput(cell)
  }
  focusCell(cell)
})

ui.outputSelect.addEventListener('change', () => setOutput(parseKey(ui.outputSelect.value)))

ui.pct.addEventListener('input', () => {
  ui.pctValue.textContent = `±${ui.pct.value}%`
  analyse()
  paintGrid()
})

async function loadSample(file: string, name: string) {
  ui.samples.querySelectorAll('button').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.file === file)))
  try {
    const res = await fetch(`${import.meta.env.BASE_URL}samples/${file}`)
    if (!res.ok) throw new Error(res.statusText)
    load(Book.fromFile(await res.arrayBuffer()), `Sample: ${name}`)
  } catch (err) {
    showNotice(`Could not load the sample (${(err as Error).message}).`)
  }
}

async function loadFile(file: File) {
  ui.samples.querySelectorAll('button').forEach((b) => b.setAttribute('aria-pressed', 'false'))
  try {
    load(Book.fromFile(await file.arrayBuffer()), file.name)
  } catch (err) {
    showNotice(`Could not read ${file.name} as a spreadsheet (${(err as Error).message}).`)
  }
}

for (const { file, name } of SAMPLES) {
  const button = Object.assign(document.createElement('button'), { type: 'button', textContent: name })
  button.dataset.file = file
  button.addEventListener('click', () => loadSample(file, name))
  ui.samples.append(button)
}

ui.file.addEventListener('change', () => {
  if (ui.file.files?.[0]) loadFile(ui.file.files[0])
  ui.file.value = ''
})

for (const type of ['dragenter', 'dragover']) {
  window.addEventListener(type, (e) => {
    e.preventDefault()
    ui.dropzone.classList.add('dragging')
  })
}
window.addEventListener('dragleave', (e) => {
  if (!(e as DragEvent).relatedTarget) ui.dropzone.classList.remove('dragging')
})
window.addEventListener('drop', (e) => {
  e.preventDefault()
  ui.dropzone.classList.remove('dragging')
  const file = (e as DragEvent).dataTransfer?.files[0]
  if (file) loadFile(file)
})

loadSample(SAMPLES[0].file, SAMPLES[0].name)

