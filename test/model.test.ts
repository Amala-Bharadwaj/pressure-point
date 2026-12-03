import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { Book, type Analysis, pathTo, tokenize } from '../src/model'

const PCT = 0.2

function load(name: string): Book {
  return Book.fromFile(readFileSync(new URL(`../public/samples/${name}`, import.meta.url)))
}

function find(analysis: Analysis, label: string) {
  const result = analysis.results.find((r) => r.driver.label === label)
  if (!result) throw new Error(`no driver labelled ${label}`)
  return result
}

function rank(analysis: Analysis, label: string): number {
  return analysis.results.indexOf(find(analysis, label))
}

function expectClose(actual: number | null, expected: number, message: string) {
  expect(actual, message).not.toBeNull()
  expect(Math.abs(actual! - expected), message).toBeLessThanOrEqual(1e-9 * Math.max(1, Math.abs(expected)))
}

function expectMatches<P extends Record<string, number>>(
  analysis: Analysis,
  model: (p: P) => number,
  base: P,
  drivers: Record<string, keyof P>,
) {
  expectClose(analysis.base, model(base), 'base')
  for (const [label, param] of Object.entries(drivers)) {
    const r = find(analysis, label)
    expectClose(r.low, model({ ...base, [param]: base[param] * (1 - PCT) }), `${label} low`)
    expectClose(r.high, model({ ...base, [param]: base[param] * (1 + PCT) }), `${label} high`)
  }
}

const runwayBase = {
  cash: 1_500_000, customers: 500, price: 149, marketing: 20_000, cac: 450, churn: 0.04,
  headcount: 8, salary: 9_000, rent: 7_000, software: 3_000, fee: 0.029, burden: 0.15, payrollGrowth: 0.03,
}

function runway(p: typeof runwayBase): number {
  let cash = p.cash
  let customers = p.customers
  let payroll = p.headcount * p.salary * (1 + p.burden)
  let solvent = true
  let months = 0
  for (let m = 1; m <= 60; m++) {
    if (m > 1) payroll *= 1 + p.payrollGrowth
    customers = customers * (1 - p.churn) + p.marketing / p.cac
    const revenue = customers * p.price * (1 - p.fee)
    const start = cash
    cash += revenue - payroll - p.rent - p.software - p.marketing
    const now: boolean = solvent && cash > 0
    months += now ? 1 : solvent ? start / (start - cash) : 0
    solvent = now
  }
  return months
}

const mortgageBase = {
  price: 450_000, down: 0.2, rate: 0.065, years: 30, taxRate: 0.011, insurance: 1_800, hoa: 250,
  pmiThreshold: 0.2, pmiRate: 0.005,
}

function mortgage(p: typeof mortgageBase): number {
  const loan = p.price * (1 - p.down)
  const r = p.rate / 12
  const principalAndInterest = (loan * r) / (1 - (1 + r) ** -(p.years * 12))
  const pmi = p.down < p.pmiThreshold ? (loan * p.pmiRate) / 12 : 0
  return principalAndInterest + (p.price * p.taxRate) / 12 + p.insurance / 12 + pmi + p.hoa
}

const dcfBase = {
  revenue: 2_000_000, growth: 0.12, margin: 0.22, tax: 0.25, capex: 0.05, wacc: 0.1, terminal: 0.025, workingCapital: 0.15,
}

function dcf(p: typeof dcfBase): number {
  let previous = p.revenue
  let factor = 1
  let value = 0
  let fcf = 0
  for (let year = 1; year <= 5; year++) {
    const revenue = previous * (1 + p.growth)
    const ebitda = revenue * p.margin
    fcf = ebitda - ebitda * p.tax - revenue * p.capex - p.workingCapital * (revenue - previous)
    factor /= 1 + p.wacc
    value += fcf * factor
    previous = revenue
  }
  return value + ((fcf * (1 + p.terminal)) / (p.wacc - p.terminal)) * factor
}

describe('startup runway', () => {
  const book = load('startup-runway.xlsx')
  const output = book.outputs()[0]
  const analysis = book.analyse(output, PCT)

  it('picks runway as the headline output', () => {
    expect(book.address(output)).toBe('Summary!B2')
  })

  it('finds every assumption and both hidden constants', () => {
    const inputs = analysis.results.filter((r) => r.driver.kind === 'input').map((r) => book.address(r.driver.cells[0]))
    expect(inputs.sort()).toEqual(Array.from({ length: 11 }, (_, i) => `Assumptions!B${i + 2}`).sort())
    const constants = analysis.results.filter((r) => r.driver.kind === 'constant')
    expect(constants.map((r) => [r.driver.label, r.driver.cells.length]).sort()).toEqual([
      ['15% in Payroll', 1],
      ['3% in Payroll', 59],
    ])
  })

  it('recomputes every perturbation to match an independent implementation', () => {
    expectMatches(analysis, runway, runwayBase, {
      'Starting cash': 'cash',
      'Customers today': 'customers',
      'Monthly price per customer': 'price',
      'Monthly marketing spend': 'marketing',
      'Customer acquisition cost': 'cac',
      'Monthly churn': 'churn',
      Headcount: 'headcount',
      'Monthly salary per person': 'salary',
      'Office rent per month': 'rent',
      'Software and tools per month': 'software',
      'Payment processing fee': 'fee',
      '15% in Payroll': 'burden',
      '3% in Payroll': 'payrollGrowth',
    })
  })

  it('ranks churn above rent', () => {
    expect(rank(analysis, 'Monthly churn')).toBeLessThan(rank(analysis, 'Office rent per month'))
  })

  it('leaves the workbook unchanged after analysis', () => {
    expect(book.value(output)).toBeCloseTo(runway(runwayBase), 9)
    expect(book.formula({ sheet: 1, row: 5, col: 4 })).toBe('=E5*(1+3%)')
  })

  it('traces the path from a driver to the output', () => {
    const { chain, cells } = pathTo(analysis, find(analysis, 'Monthly churn').driver)
    expect(chain[0]).toBe('0:6:1')
    expect(chain.at(-1)).toBe('2:1:1')
    expect(cells.size).toBeGreaterThan(chain.length)
  })
})

describe('mortgage', () => {
  const book = load('mortgage.xlsx')
  const output = book.outputs()[0]
  const analysis = book.analyse(output, PCT)

  it('picks total monthly payment as the headline output', () => {
    expect(book.label(output)).toBe('Total monthly payment')
  })

  it('finds the inputs and the mortgage insurance constants', () => {
    expect(analysis.results.filter((r) => r.driver.kind === 'input')).toHaveLength(7)
    expect(analysis.results.filter((r) => r.driver.kind === 'constant').map((r) => r.driver.label).sort()).toEqual([
      '0.5% in Mortgage insurance per month',
      '20% in Mortgage insurance per month',
    ])
  })

  it('recomputes every perturbation to match an independent implementation', () => {
    expectMatches(analysis, mortgage, mortgageBase, {
      'Home price': 'price',
      'Down payment': 'down',
      'Annual interest rate': 'rate',
      'Loan term (years)': 'years',
      'Property tax rate per year': 'taxRate',
      'Home insurance per year': 'insurance',
      'HOA dues per month': 'hoa',
      '20% in Mortgage insurance per month': 'pmiThreshold',
      '0.5% in Mortgage insurance per month': 'pmiRate',
    })
  })

  it('ranks the interest rate above HOA dues', () => {
    expect(rank(analysis, 'Annual interest rate')).toBeLessThan(rank(analysis, 'HOA dues per month'))
    expect(analysis.results[0].driver.label).toBe('Home price')
  })
})

describe('DCF valuation', () => {
  const book = load('dcf-valuation.xlsx')
  const output = book.outputs()[0]
  const analysis = book.analyse(output, PCT)

  it('picks enterprise value as the headline output', () => {
    expect(book.label(output)).toBe('Enterprise value')
  })

  it('finds the inputs and the working capital constant', () => {
    expect(analysis.results.filter((r) => r.driver.kind === 'input')).toHaveLength(7)
    const constants = analysis.results.filter((r) => r.driver.kind === 'constant')
    expect(constants.map((r) => [r.driver.label, r.driver.cells.length])).toEqual([['15% in Working capital investment', 5]])
  })

  it('recomputes every perturbation to match an independent implementation', () => {
    expectMatches(analysis, dcf, dcfBase, {
      'Revenue last year': 'revenue',
      'Revenue growth per year': 'growth',
      'EBITDA margin': 'margin',
      'Tax rate': 'tax',
      'Capex as share of revenue': 'capex',
      'Discount rate (WACC)': 'wacc',
      'Terminal growth rate': 'terminal',
      '15% in Working capital investment': 'workingCapital',
    })
  })

  it('ranks the margin and discount rate at the top, above capex', () => {
    expect(analysis.results.slice(0, 2).map((r) => r.driver.label).sort()).toEqual(['Discount rate (WACC)', 'EBITDA margin'])
    expect(rank(analysis, 'Discount rate (WACC)')).toBeLessThan(rank(analysis, 'Capex as share of revenue'))
  })
})

describe('formula parsing', () => {
  it('finds numeric literals but not references, sheet names or strings', () => {
    const numbers = tokenize("=Sheet1!A1*1.07+'Q1 2024'!B2*7%-ROUND(C3,2)&\"5\"+SUM(1:3)")
      .filter((t) => t.type === 'number')
      .map((t) => t.text)
    expect(numbers).toEqual(['1.07', '7%', '2'])
  })

  it('lists functions the engine cannot evaluate', () => {
    const book = new Book([{ name: 'S', rows: [[1, '=FOOBAR(A1)+SUM(A1)', '=(A1+2)']], formats: [] }])
    expect(book.unsupportedFunctions()).toEqual(['FOOBAR'])
  })
})
