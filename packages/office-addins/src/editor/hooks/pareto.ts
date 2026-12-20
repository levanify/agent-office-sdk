import type { ParetoPlan } from '../../model/pareto.ts'
import type { ChartView } from '../../model/preview-window.ts'
import type { Lifetime } from '@office/draw/editor'
import type { Plot } from '../../model/advanced.ts'

export function controls(life: Lifetime, anchor: HTMLInputElement, draw: () => void) {
  const box = document.createElement('fieldset'), category = document.createElement('select'), measure = document.createElement('select')
  const threshold = document.createElement('input')
  threshold.type = 'number'
  threshold.min = '0'
  threshold.max = '100'
  threshold.step = 'any'
  const add = (caption: string, input: HTMLSelectElement | HTMLInputElement) => {
    const label = document.createElement('label')
    input.setAttribute('aria-label', caption)
    label.append(caption, input)
    box.append(label)
    life.listen<HTMLElementEventMap, 'input'>(input, 'input', draw)
  }
  add('Category', category)
  add('Measure', measure)
  add('Threshold (%)', threshold)
  anchor.parentElement?.after(box)
  box.hidden = true
  let prior: { readonly category: string; readonly measure: string; readonly threshold: string } | undefined
  return {
    show(enabled: boolean) { box.hidden = !enabled },
    fields(selection: ChartView | undefined, sameSource: boolean) {
      if (!selection && category.length > 0) prior = { category: category.value, measure: measure.value, threshold: threshold.value }
      category.replaceChildren()
      measure.replaceChildren()
      threshold.value = ''
      if (!selection) return
      for (const [index, field] of selection.fields.entries()) {
        if (field.heading === undefined || selection.hiddenColumns[index] !== false) continue
        category.add(new Option(field.heading, field.heading))
        measure.add(new Option(field.heading, field.heading))
      }
      if (sameSource && prior) {
        category.value = prior.category
        measure.value = prior.measure
        threshold.value = prior.threshold
      } else if (measure.length > 1) measure.selectedIndex = 1
      prior = undefined
    },
    read: () => ({ recipe: 'CP04', category: category.value, measure: measure.value, threshold: threshold.value === '' ? undefined : threshold.valueAsNumber / 100 }),
  }
}

export function columns(plan: ParetoPlan): Plot {
  const { points, definition } = plan
  const maximum = points[0]?.amount ?? 1
  return {
    summary: definition.measure + ' and cumulative share',
    marks: points.map((point, index) => ({
      id: JSON.stringify([definition.category, definition.measure, point.key]), label: point.key, value: point.amount, series: 0,
      left: (index + 0.1) / points.length, width: 0.8 / points.length, top: 1 - point.amount / maximum, height: point.amount / maximum,
    })),
  }
}

export function addCurve(figure: HTMLElement, plan: ParetoPlan) {
  const graph = figure.querySelector('svg')
  if (!graph) return
  const ns = 'http://www.w3.org/2000/svg', line = document.createElementNS(ns, 'polyline')
  const labels = document.createElement('ol')
  const percent = (value: number) => String(Math.round(value * 10000) / 100) + '%'
  const points = plan.points.map((point, index) => {
    const label = document.createElement('li')
    label.textContent = [point.key, point.text, percent(point.cumulative)].join(' · ')
    labels.append(label)
    return String(300 * (index + 0.5) / plan.points.length) + ',' + String(180 * (1 - point.cumulative))
  })
  line.setAttribute('points', points.join(' '))
  line.setAttribute('fill', 'none')
  line.setAttribute('stroke', '#bc5317')
  line.setAttribute('stroke-width', '3')
  line.setAttribute('pointer-events', 'none')
  graph.append(line)
  const threshold = plan.definition.threshold
  if (threshold !== undefined) {
    const target = document.createElementNS(ns, 'line')
    target.setAttribute('aria-label', 'Threshold ' + percent(threshold))
    target.setAttribute('x2', '300')
    target.setAttribute('y1', String(180 * (1 - threshold)))
    target.setAttribute('y2', String(180 * (1 - threshold)))
    target.setAttribute('stroke', '#364369')
    target.setAttribute('stroke-dasharray', '5 3')
    target.setAttribute('pointer-events', 'none')
    graph.append(target)
  }
  figure.append(labels)
}
