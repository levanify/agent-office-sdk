import {
  attribute,
  child,
  childrenOf,
  elementsOf,
  everyElement,
  numberAt,
  textOf,
  type Element,
} from '../xml/element.ts'
import { wrongNumber } from './chart-numbers.ts'
import { isDeclaration, nameOf, outside, scopeIn, type Scope } from '../xml/meaning.ts'
import { found, type Found } from './fault.ts'

const axisNames: ReadonlySet<string> = new Set(['c:catAx', 'c:valAx', 'c:dateAx', 'c:serAx']),
  withoutAxes: ReadonlySet<string> = new Set(['c:pieChart', 'c:pie3DChart', 'c:ofPieChart', 'c:doughnutChart'])
const noSeriesAxis = '0'
const caches: ReadonlySet<string> = new Set(['c:numCache', 'c:strCache', 'c:numLit', 'c:strLit', 'c:lvl'])
const valueOf = (e: Element | undefined, name: string): string | undefined => attribute(child(e, name), 'val')
const proven: ReadonlySet<string> = new Set(['funnel', 'sunburst', 'treemap']),
  sides = ['chartStyle', 'chartColorStyle'] as const
const namesBelow = (e: Element): boolean =>
  elementsOf(e).some((c) => Object.keys(c.attributes).some(isDeclaration) || namesBelow(c))
export function checkNewerChart(tree: Element, relations: ReadonlySet<string>): readonly Found[] {
  const late = [...everyElement(tree)]
    .filter((e) => e.name === 'cx:ext' && namesBelow(e))
    .map(() => found('chart', 'cx:ext', 'Excel refuses an extension with short names that are explained below it'))
  const series = childrenOf(
    child(child(child(tree, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion'),
    'cx:series',
  ).filter((s) => proven.has(attribute(s, 'layoutId') ?? ''))
  if (series.length === 0) return late
  return [
    ...late,
    ...sides
      .filter((side) => !relations.has(side))
      .map((side) => found('missing part', side, 'Office refuses such a chart without its style and its colours')),
    ...series
      .filter((s) => attribute(s, 'layoutId') === 'funnel' && child(s, 'cx:axisId') !== undefined)
      .map(() => found('chart', 'cx:axisId', 'Office refuses a funnel whose series names its axis')),
  ]
}
export function checkChart(tree: Element): readonly Found[] {
  const faults: Found[] = [],
    add = (place: string, message: string): void => {
      faults.push(found('chart', place, message))
    },
    plot = child(child(tree, 'c:chart'), 'c:plotArea')
  if (plot === undefined) return [found('chart', 'c:chart', 'A chart needs a plot area')]
  const groups = elementsOf(plot).filter((e) => e.name.endsWith('Chart')),
    axes = elementsOf(plot).filter((e) => axisNames.has(e.name)),
    axisIds = axes.map((a) => valueOf(a, 'c:axId') ?? '')
  if (groups.length === 0) add('c:plotArea', 'A chart needs a kind')
  for (const id of new Set(axisIds))
    if (axisIds.filter((x) => x === id).length > 1) add(`axis ${id}`, 'Two axes have the same ID')
  for (const a of axes) {
    const cross = valueOf(a, 'c:crossAx')
    if (cross === undefined || !axisIds.includes(cross))
      add(`axis ${valueOf(a, 'c:axId') ?? ''}`, 'This axis crosses an axis that is not there')
  }
  const used = new Set<string>()
  for (const g of groups) {
    const ids = childrenOf(g, 'c:axId').map((a) => attribute(a, 'val') ?? '')
    for (const [at, id] of ids.entries()) {
      used.add(id)
      if (!axisIds.includes(id) && !(at === 2 && id === noSeriesAxis)) add(g.name, `The axis ${id} is not there`)
    }
    if (!withoutAxes.has(g.name) && ids.length < 2) add(g.name, 'This kind of chart needs two axes')
  }
  for (const id of axisIds) if (!used.has(id)) add(`axis ${id}`, 'No series uses this axis')
  const series = groups.flatMap((g) => childrenOf(g, 'c:ser'))
  for (const what of ['c:idx', 'c:order']) {
    const all = series.map((s) => valueOf(s, what) ?? '')
    for (const n of new Set(all))
      if (all.filter((x) => x === n).length > 1) add(`${what} ${n}`, 'Two series have the same number')
  }
  for (const [i, s] of series.entries()) {
    const values = child(s, 'c:val') ?? child(s, 'c:yVal')
    if (values === undefined || elementsOf(values).length === 0) add(`series ${i}`, 'This series has no values')
    const points = childrenOf(s, 'c:dPt').map((p) => valueOf(p, 'c:idx') ?? '')
    if (new Set(points).size !== points.length) add(`series ${i}`, 'Two changes are for the same point')
  }
  for (const e of everyElement(tree)) {
    if (caches.has(e.name)) checkCache(e, add)
    const wrong = wrongNumber(e)
    if (wrong !== undefined) add(e.name, wrong)
    if (e.name === 'c:numFmt' && (attribute(e, 'formatCode') ?? '') === '')
      add('c:numFmt', 'A number format cannot be blank')
    if (e.name === 'c:formatCode' && textOf(e) === '') add('c:formatCode', 'A number format cannot be blank')
    if (e.name === 'c:f' && textOf(e).trim() === '') add('c:f', 'A range is missing')
  }
  const unnamed = unnamedIn(tree, outside)
  if (unnamed !== undefined) add(unnamed, 'This short name is used and never explained')
  return faults
}
function unnamedIn(e: Element, outer: Scope): string | undefined {
  const scope = scopeIn(e, outer),
    missing = [e.name, ...Object.keys(e.attributes).filter((n) => !isDeclaration(n))].find((n) => {
      const { prefix } = nameOf(n)
      return prefix !== '' && prefix !== 'xml' && !scope.has(prefix)
    })
  if (missing !== undefined) return missing
  for (const c of elementsOf(e)) {
    const found = unnamedIn(c, scope)
    if (found !== undefined) return found
  }
  return undefined
}
function checkCache(e: Element, add: (place: string, message: string) => void): void {
  const points = childrenOf(e, 'c:pt').map((p) => numberAt(p, 'idx') ?? -1),
    count = numberAt(child(e, 'c:ptCount'), 'val')
  if (new Set(points).size !== points.length) add(e.name, 'Two points have the same number')
  if (count !== undefined && points.some((n) => n >= count)) add(e.name, 'It has more points than it says')
  if (e.name === 'c:numCache' || e.name === 'c:numLit')
    for (const p of childrenOf(e, 'c:pt'))
      if (Number.isNaN(Number(textOf(child(p, 'c:v')))) && !textOf(child(p, 'c:v')).startsWith('#'))
        add(e.name, 'A point is not a number')
}
