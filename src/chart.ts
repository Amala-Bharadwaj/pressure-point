import type { Analysis, Result } from './model'

const SVG = 'http://www.w3.org/2000/svg'
const WIDTH = 640
const LABEL_WIDTH = 210
const PAD = 70
const ROW = 44
const BAR = 18
const TOP = 30
export const MAX_ROWS = 12

export interface ChartOptions {
  selected?: Result
  formatOutput: (v: number) => string
  describe: (r: Result) => { label: string; sub: string; tooltip: string }
  onSelect: (r: Result) => void
}

function el<K extends keyof SVGElementTagNameMap>(name: K, attrs: Record<string, string | number> = {}, text?: string) {
  const node = document.createElementNS(SVG, name)
  for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v))
  if (text !== undefined) node.textContent = text
  return node
}

function barPath(from: number, to: number, y: number): string {
  const w = Math.abs(to - from)
  const r = Math.min(4, w / 2, BAR / 2)
  const dir = to >= from ? 1 : -1
  const end = to - dir * r
  const sweep = dir === 1 ? 1 : 0
  return [
    `M${from},${y}`,
    `H${end}`,
    `A${r},${r} 0 0 ${sweep} ${to},${y + r}`,
    `V${y + BAR - r}`,
    `A${r},${r} 0 0 ${sweep} ${end},${y + BAR}`,
    `H${from}`,
    'Z',
  ].join(' ')
}

export function renderTornado(container: HTMLElement, analysis: Analysis, opts: ChartOptions): void {
  container.replaceChildren()
  const shown = analysis.results.filter((r) => r.swing > 0).slice(0, MAX_ROWS)
  if (!shown.length) {
    container.append(Object.assign(document.createElement('p'), { className: 'empty', textContent: 'None of the inputs feeding this cell change it.' }))
    return
  }

  const values = shown.flatMap((r) => [r.low, r.high]).filter((v): v is number => v !== null && Number.isFinite(v))
  let min = Math.min(analysis.base, ...values)
  let max = Math.max(analysis.base, ...values)
  if (min === max) [min, max] = [min - 1, max + 1]
  const x0 = LABEL_WIDTH + PAD
  const x1 = WIDTH - PAD
  const x = (v: number) => x0 + ((v - min) / (max - min)) * (x1 - x0)
  const height = TOP + shown.length * ROW + 8

  const svg = el('svg', { viewBox: `0 0 ${WIDTH} ${height}`, role: 'img', class: 'tornado' })
  svg.append(el('title', {}, `Inputs ranked by how much they move the output`))

  const baseX = x(analysis.base)
  svg.append(
    el('text', { x: baseX, y: 12, class: 'axis-label', 'text-anchor': 'middle' }, `base ${opts.formatOutput(analysis.base)}`),
    el('line', { x1: baseX, x2: baseX, y1: TOP - 10, y2: height - 4, class: 'baseline' }),
  )

  const tooltip = document.createElement('div')
  tooltip.className = 'tooltip'
  tooltip.hidden = true

  shown.forEach((result, i) => {
    const y = TOP + i * ROW
    const barY = y + (ROW - BAR) / 2
    const { label, sub, tooltip: tip } = opts.describe(result)
    const selected = result === opts.selected
    const g = el('g', { class: `row${selected ? ' selected' : ''}`, tabindex: 0, role: 'button', 'aria-label': `${label}: ${tip}` })

    g.append(el('rect', { x: 0, y, width: WIDTH, height: ROW, rx: 6, class: 'row-bg' }))
    g.append(el('text', { x: 12, y: y + 19, class: 'row-label' }, label.length > 30 ? label.slice(0, 29) + '…' : label))
    g.append(el('text', { x: 12, y: y + 34, class: `row-sub${result.driver.kind === 'constant' ? ' hidden-constant' : ''}` }, sub))

    const bars = [
      { v: result.low, cls: 'bar low' },
      { v: result.high, cls: 'bar high' },
    ]
      .filter((b): b is { v: number; cls: string } => b.v !== null && b.v !== analysis.base)
      .sort((a, b) => Math.abs(b.v - analysis.base) - Math.abs(a.v - analysis.base))
    for (const b of bars) g.append(el('path', { d: barPath(baseX, x(b.v), barY), class: b.cls }))

    if (result.low === null || result.high === null) {
      g.append(el('text', { x: baseX + 8, y: barY + 13, class: 'value' }, 'formula error'))
    } else if (selected) {
      for (const v of [result.low, result.high]) {
        const right = v >= analysis.base
        g.append(el('text', { x: x(v) + (right ? 6 : -6), y: barY + 13, class: 'value', 'text-anchor': right ? 'start' : 'end' }, opts.formatOutput(v)))
      }
    }

    g.addEventListener('click', () => opts.onSelect(result))
    g.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault()
        opts.onSelect(result)
      }
    })
    g.addEventListener('pointermove', (e) => {
      tooltip.hidden = false
      tooltip.innerHTML = `<strong></strong><span></span>`
      tooltip.querySelector('strong')!.textContent = label
      tooltip.querySelector('span')!.textContent = tip
      const box = container.getBoundingClientRect()
      tooltip.style.left = `${Math.min(e.clientX - box.left + 14, box.width - 240)}px`
      tooltip.style.top = `${e.clientY - box.top + 14}px`
    })
    g.addEventListener('pointerleave', () => (tooltip.hidden = true))
    svg.append(g)
  })

  container.append(svg, tooltip)
}
