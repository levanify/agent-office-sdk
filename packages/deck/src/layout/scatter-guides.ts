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
  ).opened
}
export function scatterGuides(
  tree: Element,
  note: (why: string) => void,
): { readonly bars: Chart; readonly guides?: Chart } | undefined {
  const plot = at(tree, 'c:chart', 'c:plotArea')
  if (plot === undefined) return undefined
  const groups = elementsOf(plot).filter((e) => e.name.endsWith('Chart'))
  const scatter = groups.filter((g) => g.name === 'c:scatterChart')
  const [dots] = scatter
  if (dots === undefined || !groups.some((g) => g.name === 'c:barChart')) return undefined
  const base = layer(tree, groups, false)
  if (base.kind === 'kept') return undefined
  const [x, y] = ids(dots)
  const axes = childrenOf(plot, 'c:valAx')
  const valid =
    x !== undefined &&
    y !== undefined &&
    x !== y &&
    ids(dots).length === 2 &&
    axes.some((e) => value(e, 'c:axId') === x && value(e, 'c:crossAx') === y) &&
    axes.some((e) => value(e, 'c:axId') === y && value(e, 'c:crossAx') === x) &&
    !groups.some((g) => g !== dots && ids(g).some((id) => id === x || id === y))
  if (valid && scatter.length === 1 && child(plot, 'c:dTable') === undefined) {
    const other = layer(tree, groups, true)
    if (other.kind !== 'kept') {
      const p = other.chart.spec.plot
      if (p.kind === 'dots' && p.first.x.hidden && p.first.y.hidden) return { bars: base.chart, guides: other.chart }
    }
  }
  note('The scatter layer cannot be drawn on these axes. Only the category series are shown')
  return { bars: base.chart }
}
