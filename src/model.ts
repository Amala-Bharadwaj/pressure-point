import { HyperFormula, type RawCellContent, type SimpleCellAddress } from 'hyperformula'
import * as XLSX from 'xlsx'

export type Cell = SimpleCellAddress

export interface Sheet {
  name: string
  rows: RawCellContent[][]
  formats: (string | undefined)[][]
}

export interface Literal {
  cell: Cell
  formula: string
  start: number
  end: number
}

export interface Driver {
  kind: 'input' | 'constant'
  label: string
  base: number
  cells: Cell[]
  text?: string
  literals?: Literal[]
}

export interface Result {
  driver: Driver
  low: number | null
  high: number | null
  swing: number
}

export interface Analysis {
  output: Cell
  base: number
  precedents: Map<string, Cell[]>
  results: Result[]
}

const STRUCTURAL_CONSTANTS = new Set([0, 1, 12, 52, 100, 360, 365, 1000])

export const key = (c: Cell) => `${c.sheet}:${c.row}:${c.col}`

export function columnName(col: number): string {
  let name = ''
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  }
  return name
}

export function readSheets(data: ArrayBuffer | Uint8Array): Sheet[] {
  const wb = XLSX.read(data, { type: 'array', cellFormula: true, cellNF: true, sheetStubs: true })
  return wb.SheetNames.map((name) => {
    const ws = wb.Sheets[name]
    const rows: RawCellContent[][] = []
    const formats: (string | undefined)[][] = []
    if (ws['!ref']) {
      const range = XLSX.utils.decode_range(ws['!ref'])
      for (let r = 0; r <= range.e.r; r++) {
        rows.push([])
        formats.push([])
        for (let c = 0; c <= range.e.c; c++) {
          const cell: XLSX.CellObject | undefined = ws[XLSX.utils.encode_cell({ r, c })]
          rows[r].push(cell ? content(cell) : null)
          formats[r].push(cell?.z === 'General' ? undefined : (cell?.z as string | undefined))
        }
      }
    }
    return { name, rows, formats }
  })
}

function content(cell: XLSX.CellObject): RawCellContent {
  if (cell.f) return '=' + cell.f.replace(/_xlfn\.|_xlws\./g, '')
  if (cell.t === 'n' || cell.t === 'b' || cell.t === 's') return cell.v as RawCellContent
  if (cell.t === 'd') return (cell.v as Date).getTime() / 86400000 + 25569
  return null
}

interface Token {
  type: 'number' | 'ref' | 'sheet' | 'other'
  text: string
  start: number
  end: number
}

const REF = /^\$?[A-Z]{1,3}\$?\d+$/i

export function tokenize(formula: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]
    const start = i
    if (ch === '"') {
      i = formula.indexOf('"', i + 1) + 1 || formula.length
      tokens.push({ type: 'other', text: formula.slice(start, i), start, end: i })
    } else if (ch === "'") {
      i = formula.indexOf("'!", i + 1) + 2 || formula.length
      tokens.push({ type: 'sheet', text: formula.slice(start, i), start, end: i })
    } else if (/[A-Za-z_$]/.test(ch)) {
      while (i < formula.length && /[A-Za-z0-9_$.]/.test(formula[i])) i++
      const text = formula.slice(start, i)
      if (formula[i] === '!') {
        i++
        tokens.push({ type: 'sheet', text: formula.slice(start, i), start, end: i })
      } else {
        tokens.push({ type: REF.test(text) ? 'ref' : 'other', text, start, end: i })
      }
    } else if (/[0-9.]/.test(ch)) {
      const match = /^(\d*\.?\d+(?:[eE][+-]?\d+)?)%?/.exec(formula.slice(i))
      i += match ? match[0].length : 1
      const nearRange = formula[start - 1] === ':' || formula[i] === ':'
      tokens.push({ type: match && !nearRange ? 'number' : 'other', text: formula.slice(start, i), start, end: i })
    } else {
      i++
      tokens.push({ type: 'other', text: ch, start, end: i })
    }
  }
  return tokens
}

export function literalValue(text: string): number {
  return text.endsWith('%') ? parseFloat(text) / 100 : parseFloat(text)
}

export class Book {
  readonly hf: HyperFormula
  readonly sheets: Sheet[]

  constructor(sheets: Sheet[]) {
    this.hf = HyperFormula.buildFromSheets(
      Object.fromEntries(sheets.map((s) => [s.name, s.rows])),
      { licenseKey: 'gpl-v3' },
    )
    this.sheets = [...sheets].sort((a, b) => this.hf.getSheetId(a.name)! - this.hf.getSheetId(b.name)!)
  }

  static fromFile(data: ArrayBuffer | Uint8Array): Book {
    return new Book(readSheets(data))
  }

  value(cell: Cell): number | null {
    const v = this.hf.getCellValue(cell)
    return typeof v === 'number' ? v : null
  }

  display(cell: Cell): string {
    const v = this.hf.getCellValue(cell)
    if (v === null || v === undefined) return ''
    if (typeof v === 'object') return v.value
    if (typeof v !== 'number') return String(v)
    return formatNumber(v, this.format(cell))
  }

  format(cell: Cell): string | undefined {
    return this.sheets[cell.sheet]?.formats[cell.row]?.[cell.col]
  }

  formula(cell: Cell): string | undefined {
    return this.hf.getCellFormula(cell)
  }

  address(cell: Cell): string {
    return `${this.sheets[cell.sheet].name}!${columnName(cell.col)}${cell.row + 1}`
  }

  label(cell: Cell): string {
    const rows = this.sheets[cell.sheet].rows
    for (let c = cell.col - 1; c >= 0; c--) {
      const v = rows[cell.row][c]
      if (typeof v === 'string' && v.trim() && !v.startsWith('=')) return v.trim()
    }
    for (let r = cell.row - 1; r >= 0; r--) {
      const v = rows[r][cell.col]
      if (typeof v === 'string' && v.trim() && !v.startsWith('=')) return v.trim()
    }
    return this.address(cell)
  }

  unsupportedFunctions(): string[] {
    const known = new Set(this.hf.getRegisteredFunctionNames())
    const missing = new Set<string>()
    for (const sheet of this.sheets) {
      for (const row of sheet.rows) {
        for (const v of row) {
          if (typeof v !== 'string' || !v.startsWith('=')) continue
          const tokens = tokenize(v)
          tokens.forEach((t, i) => {
            const name = t.text.toUpperCase()
            if (t.type === 'other' && /^[A-Z_][A-Z0-9_.]*$/.test(name) && tokens[i + 1]?.text === '(' && !known.has(name)) {
              missing.add(name)
            }
          })
        }
      }
    }
    return [...missing].sort()
  }

  precedents(cell: Cell): Cell[] {
    const out: Cell[] = []
    for (const p of this.hf.getCellPrecedents(cell)) {
      if (!('start' in p)) {
        out.push(p)
        continue
      }
      const { height, width } = this.hf.getSheetDimensions(p.start.sheet)
      for (let r = p.start.row; r <= Math.min(p.end.row, height - 1); r++) {
        for (let c = p.start.col; c <= Math.min(p.end.col, width - 1); c++) {
          out.push({ sheet: p.start.sheet, row: r, col: c })
        }
      }
    }
    return out
  }

  trace(output: Cell): Map<string, Cell[]> {
    const graph = new Map<string, Cell[]>()
    const stack = [output]
    while (stack.length) {
      const cell = stack.pop()!
      if (graph.has(key(cell))) continue
      const deps = this.hf.doesCellHaveFormula(cell) ? this.precedents(cell) : []
      graph.set(key(cell), deps)
      stack.push(...deps)
    }
    return graph
  }

  isCandidateOutput(cell: Cell): boolean {
    return this.hf.doesCellHaveFormula(cell) && this.value(cell) !== null
  }

  outputs(): Cell[] {
    const sinks: { cell: Cell; size: number }[] = []
    this.sheets.forEach((sheet, s) => {
      sheet.rows.forEach((row, r) => {
        row.forEach((_, c) => {
          const cell = { sheet: s, row: r, col: c }
          const feedsAnother = this.hf.getCellDependents(cell).some((d) => 'start' in d || this.isCandidateOutput(d))
          if (this.isCandidateOutput(cell) && !feedsAnother) {
            sinks.push({ cell, size: this.trace(cell).size })
          }
        })
      })
    })
    return sinks.sort((a, b) => b.size - a.size).map((s) => s.cell)
  }

  drivers(graph: Map<string, Cell[]>): Driver[] {
    const inputs: Driver[] = []
    const groups = new Map<string, Driver>()
    for (const k of graph.keys()) {
      const [sheet, row, col] = k.split(':').map(Number)
      const cell = { sheet, row, col }
      const formula = this.formula(cell)
      if (!formula) {
        const v = this.value(cell)
        if (v !== null) inputs.push({ kind: 'input', label: this.label(cell), base: v, cells: [cell] })
        continue
      }
      const tokens = tokenize(formula)
      const skeleton = tokens.map((t) => (t.type === 'ref' ? '#' : t.type === 'sheet' ? '' : t.text)).join('')
      tokens
        .filter((t) => t.type === 'number' && !STRUCTURAL_CONSTANTS.has(literalValue(t.text)))
        .forEach((t, ordinal) => {
          const id = `${sheet}|${skeleton}|${ordinal}`
          let group = groups.get(id)
          if (!group) {
            group = { kind: 'constant', label: '', text: t.text, base: literalValue(t.text), cells: [], literals: [] }
            groups.set(id, group)
          }
          group.cells.push(cell)
          group.literals!.push({ cell, formula, start: t.start, end: t.end })
        })
    }
    for (const group of groups.values()) {
      group.cells.sort((a, b) => a.row - b.row || a.col - b.col)
      group.label = `${group.text} in ${this.label(group.cells[0])}`
    }
    return [...inputs, ...groups.values()]
  }

  apply(driver: Driver, value: number | null): void {
    if (driver.kind === 'input') {
      this.hf.setCellContents(driver.cells[0], value ?? driver.base)
      return
    }
    this.hf.batch(() => {
      for (const lit of driver.literals!) {
        const formula = value === null ? lit.formula : lit.formula.slice(0, lit.start) + String(value) + lit.formula.slice(lit.end)
        this.hf.setCellContents(lit.cell, formula)
      }
    })
  }

  analyse(output: Cell, pct: number): Analysis {
    const base = this.value(output)
    if (base === null) throw new Error(`${this.address(output)} does not evaluate to a number`)
    const precedents = this.trace(output)
    const results = this.drivers(precedents).map((driver) => {
      this.apply(driver, driver.base * (1 - pct))
      const low = this.value(output)
      this.apply(driver, driver.base * (1 + pct))
      const high = this.value(output)
      this.apply(driver, null)
      const swing = low === null || high === null ? Infinity : Math.abs(high - low)
      return { driver, low, high, swing }
    })
    results.sort((a, b) => b.swing - a.swing)
    return { output, base, precedents, results }
  }
}

export function pathTo(analysis: Analysis, driver: Driver): { cells: Set<string>; chain: string[] } {
  const targets = new Set(driver.cells.map(key))
  const reaches = new Map<string, boolean>()
  const visit = (k: string): boolean => {
    if (reaches.has(k)) return reaches.get(k)!
    reaches.set(k, targets.has(k))
    const hit = targets.has(k) || (analysis.precedents.get(k) ?? []).map((c) => visit(key(c))).some(Boolean)
    reaches.set(k, hit)
    return hit
  }
  visit(key(analysis.output))

  const parent = new Map<string, string>()
  const queue = [key(analysis.output)]
  const seen = new Set(queue)
  let found = targets.has(queue[0]) ? queue[0] : undefined
  while (queue.length && !found) {
    const k = queue.shift()!
    for (const c of analysis.precedents.get(k) ?? []) {
      const ck = key(c)
      if (seen.has(ck) || !reaches.get(ck)) continue
      seen.add(ck)
      parent.set(ck, k)
      if (targets.has(ck)) {
        found = ck
        break
      }
      queue.push(ck)
    }
  }
  const chain: string[] = []
  for (let k = found; k; k = parent.get(k)) chain.push(k)
  return { cells: new Set([...reaches].filter(([, hit]) => hit).map(([k]) => k)), chain }
}

export function formatNumber(v: number, format?: string): string {
  if (format) {
    try {
      return XLSX.SSF.format(format, v)
    } catch {}
  }
  if (Number.isInteger(v)) return v.toLocaleString('en-US')
  const digits = Math.abs(v) >= 100 ? 0 : Math.abs(v) >= 1 ? 2 : 4
  return v.toLocaleString('en-US', { maximumFractionDigits: digits })
}
