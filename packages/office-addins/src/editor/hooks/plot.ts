import { chartZoom } from './chart-zoom.ts'
import { previewControls } from './preview-window.ts'
import { addCurve, columns, controls } from './pareto.ts'
import type { ExcelPane } from '../../excel/excel.ts'
import { markPanel } from './mark-panel.ts'
import type { MarkStyles } from '../../model/mark-style.ts'
import { isRefusal } from '@office/core'
import type { Lifetime } from '@office/draw/editor'
import { advanced, type Plot } from '../../model/advanced.ts'
import type { Selection } from '../../model/selection.ts'

function picture(plan: Plot, kind: string, styles: MarkStyles, selected: string | undefined) {
  const figure = document.createElement('figure'), caption = document.createElement('figcaption')
  caption.textContent = plan.summary
  const ns = 'http://www.w3.org/2000/svg', graph = document.createElementNS(ns, 'svg')
  graph.setAttribute('role', 'img')
  graph.setAttribute('aria-label', kind + ' preview')
  graph.setAttribute('viewBox', '-6 -6 312 192')
  for (const mark of plan.marks) {
    const rect = document.createElementNS(ns, 'rect'), title = document.createElementNS(ns, 'title')
    const { label, color } = styles.appearance(mark)
    rect.setAttribute('role', 'button')
    rect.setAttribute('tabindex', '0')
    rect.setAttribute('aria-label', label)
    rect.setAttribute('aria-pressed', String(mark.id === selected))
    rect.dataset['id'] = mark.id
    rect.dataset['value'] = String(mark.value)
    title.textContent = label + ' · ' + String(mark.value)
    rect.append(title)
    const x = mark.left * 300, y = mark.top * 180, center = y + mark.height * 90
    rect.setAttribute('x', String(mark.milestone ? x - 4 : x))
    rect.setAttribute('y', String(mark.milestone ? center - 4 : y))
    rect.setAttribute('width', String(mark.milestone ? 8 : mark.width * 300))
    rect.setAttribute('height', String(mark.milestone ? 8 : mark.height * 180))
    rect.setAttribute('fill', color)
    if (mark.milestone) rect.setAttribute('transform', 'rotate(45 ' + String(x) + ' ' + String(center) + ')')
    graph.append(rect)
  }
  const canvas = document.createElement('div')
  canvas.className = 'chart-canvas'
  canvas.setAttribute('role', 'region')
  canvas.setAttribute('aria-label', 'Chart canvas')
  canvas.tabIndex = 0
  canvas.append(graph)
  figure.append(canvas, caption)
  return figure
}

function sourceKey(source: Selection, kind: string) {
  const roles = kind === 'CP04' ? 0 : kind === 'gantt' ? 3 : kind === 'units' ? 2 : 1
  const headings = source.fields.slice(0, roles).map((field) => field.heading?.trim())
  return JSON.stringify([source.sheetId, source.row, source.column, source.table?.id, source.definedName, kind, headings])
}

export function previews(life: Lifetime, pane: Pick<ExcelPane, 'compose' | 'previewWindow'>) {
  const kind = document.getElementById('kind'), anchor = document.getElementById('anchor'), output = document.getElementById('plot')
  if (!(kind instanceof HTMLSelectElement) || !(anchor instanceof HTMLInputElement) || !output) throw new Error('Missing preview controls')
  const zoom = chartZoom(life, output)
  let source: Selection | undefined
  let address: string | undefined
  let warning: string | undefined
  let data: readonly (readonly unknown[])[] = []
  const draw = (refreshed = false) => {
    const ranked = kind.value === 'CP04'
    options.show(ranked && source !== undefined && warning === undefined)
    const bridge = kind.value === 'bridge' || kind.value === 'reverse'
    if (anchor.parentElement) anchor.parentElement.hidden = !bridge
    if (kind.value === '' || data.length === 0) {
      panel.show(undefined)
      zoom.show(warning ?? '')
      return
    }
    const result = ranked && source ? pane.compose(source, options.read(), region.read()) : undefined
    const plan = result === undefined ? advanced(kind.value, data, anchor.valueAsNumber) : isRefusal(result) ? result : columns(result)
    const { styles, selected } = panel.show(isRefusal(plan) ? undefined : plan, refreshed)
    if (isRefusal(plan)) return zoom.show(plan.message)
    const figure = picture(plan, kind.selectedOptions[0]?.text ?? 'Chart', styles, selected)
    if (result && !isRefusal(result)) addCurve(figure, result)
    zoom.show(figure)
  }
  const options = controls(life, anchor, () => draw())
  const panel = markPanel(life, output, draw)
  life.listen<HTMLElementEventMap, 'change'>(kind, 'change', () => { panel.reset(); zoom.fit(); draw() })
  life.listen<HTMLElementEventMap, 'input'>(anchor, 'input', () => draw())
  const region = previewControls(life, kind, () => update(false))
  const update = (keep: boolean) => {
    if (!keep) zoom.fit()
    panel.reset(keep)
    const area = region.read()
    const view = source && area ? pane.previewWindow(source, area) : source
    warning = isRefusal(view) ? view.message : undefined
    const cells = isRefusal(view) ? undefined : view
    options.fields(cells, keep)
    data = cells?.rows.map((row) => row.map((cell) => cell.kind === 'error' ? null : cell.value)) ?? []
    kind.disabled = !source
    draw(keep && source !== undefined)
  }
  return (snapshot?: Selection) => {
    if (!snapshot) address = source && !region.read() ? sourceKey(source, kind.value) : undefined
    const keep = address !== undefined && (!snapshot || sourceKey(snapshot, kind.value) === address)
    source = snapshot
    region.load(snapshot)
    update(keep)
  }
}
