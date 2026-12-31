import { openToDraw, type Chart } from '@office/draw'
import { at, child, childrenOf, elementsOf, mapElements, withChildren, type Element } from '@office/ooxml'

const value = (e: Element, tag: string) => child(e, tag)?.attributes['val']
const ids = (group: Element) => childrenOf(group, 'c:axId').map((e) => e.attributes['val'])
function layer(tree: Element, groups: readonly Element[], scatter: boolean) {
  const includes = (e: Element) => (e.name === 'c:scatterChart') === scatter
  const axes = new Set(groups.filter(includes).flatMap(ids))
  const order = groups.flatMap((g) => childrenOf(g, 'c:ser').map(() => includes(g)))
  return openToDraw(
    mapElements(tree, (e) => {
      if (e.name === 'c:plotArea')
        return withChildren(
          e,
          e.children.filter(
            (n) =>
              typeof n === 'string' ||
              (n.name.endsWith('Chart') ? includes(n) : !n.name.endsWith('Ax') || axes.has(value(n, 'c:axId'))),
          ),
        )
      if (e.name !== 'c:legend') return e
      return withChildren(
        e,
        e.children.flatMap((n) => {
          if (typeof n === 'string' || n.name !== 'c:legendEntry') return [n]
          const index = Number(value(n, 'c:idx'))
          if (!order[index]) return []
          const val = String(order.slice(0, index).filter(Boolean).length)
          return [mapElements(n, (x) => (x.name === 'c:idx' ? { ...x, attributes: { ...x.attributes, val } } : x))]
        }),
      )
    }),
  )
}
export function scatterGuides(
  tree: Element,
  note: (why: string) => void,
): { readonly bars: Chart; readonly guides?: Pick<Chart, 'spec'> & { readonly shared?: 'x' | 'y' } } | undefined {
  const plot = at(tree, 'c:chart', 'c:plotArea')
  if (plot === undefined) return undefined
  const groups = elementsOf(plot).filter((e) => e.name.endsWith('Chart'))
  const scatter = groups.filter((g) => g.name === 'c:scatterChart')
  const [dots] = scatter
  const bar = groups.find((g) => g.name === 'c:barChart')
  if (dots === undefined || bar === undefined) return undefined
  const { opened: base, notes } = layer(tree, groups, false)
  if (base.kind === 'kept') return undefined
  notes.forEach(note)
  const [x, y] = ids(dots)
  const axes = childrenOf(plot, 'c:valAx')
  const flat = value(bar, 'c:barDir') === 'bar'
  const [category, primary] = ids(bar)
  const [shared, auxiliary] = flat ? [x, y] : [y, x]
  const crosses = (id: string, other: string) =>
    axes.filter((a) => value(a, 'c:axId') === id).length === 1 &&
    axes.some((a) => value(a, 'c:axId') === id && value(a, 'c:crossAx') === other)
  const common =
    category !== undefined &&
    shared !== undefined &&
    auxiliary !== undefined &&
    primary === shared &&
    category !== shared &&
    category !== auxiliary &&
    crosses(shared, category) &&
    crosses(auxiliary, shared) &&
    elementsOf(plot).some(
      (a) =>
        (a.name === 'c:catAx' || a.name === 'c:dateAx') &&
        value(a, 'c:axId') === category &&
        value(a, 'c:crossAx') === shared,
    ) &&
    groups.every((g) => g === dots || (ids(g)[0] === category && ids(g)[1] === primary))
  const valid =
    x !== undefined &&
    y !== undefined &&
    x !== y &&
    ids(dots).length === 2 &&
    (common ||
      (crosses(x, y) && crosses(y, x) && !groups.some((g) => g !== dots && ids(g).some((id) => id === x || id === y))))
  if (valid && scatter.length === 1 && child(plot, 'c:dTable') === undefined) {
    const { opened: other, notes: aside } = layer(tree, groups, true)
    if (other.kind !== 'kept') {
      const p = other.chart.spec.plot
      if (common && p.kind === 'dots' && p.first[flat ? 'y' : 'x'].hidden) {
        const labels = [dots, ...childrenOf(dots, 'c:ser')].flatMap((g) => childrenOf(g, 'c:dLbls'))
        if (
          labels.some(
            (l) =>
              child(l, 'c:showVal') !== undefined &&
              ['c:showCatName', 'c:showSerName', 'c:showLegendKey'].some((k) => child(l, k) === undefined),
          )
        )
          note('Scatter labels with implicit settings may omit the series name, key or X value')
        aside.forEach(note)
        return { bars: base.chart, guides: { spec: other.chart.spec, shared: flat ? 'x' : 'y' } }
      }
      if (!common && p.kind === 'dots' && p.first.x.hidden && p.first.y.hidden) {
        aside.forEach(note)
        return { bars: base.chart, guides: other.chart }
      }
    }
  }
  note('The scatter layer cannot be drawn on these axes. Only the category series are shown')
  return { bars: base.chart }
}
