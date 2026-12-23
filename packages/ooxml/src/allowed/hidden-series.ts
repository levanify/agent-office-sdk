import {
  attribute,
  child,
  element,
  flagAt,
  withAttributes,
  withChildren,
  type Element,
  type Node,
} from '../xml/element.ts'

const replaced = (e: Element, name: string, change: (c: Element) => readonly Element[]): Element =>
  withChildren(
    e,
    e.children.flatMap((c): readonly Node[] => (typeof c === 'string' || c.name !== name ? [c] : change(c))),
  )
const seriesIn = (region: Element | undefined): readonly Element[] =>
  (region?.children ?? []).flatMap((c) => (typeof c !== 'string' && c.name === 'cx:series' ? [c] : []))
function shownSeries(all: readonly Element[]): ReadonlyMap<Element, Element> {
  const ownerOf = (e: Element): Element | undefined => all[Number(attribute(e, 'ownerIdx') ?? -1)],
    isHidden = (e: Element | undefined): boolean => e !== undefined && flagAt(e, 'hidden') === true,
    stay = all.filter((e) => !isHidden(e) && !isHidden(ownerOf(e)))
  return new Map(
    stay.map((e) => {
      const owner = ownerOf(e)
      return [e, owner === undefined ? e : withAttributes(e, { ownerIdx: String(stay.indexOf(owner)) })]
    }),
  )
}
export function withoutHiddenSeries(space: Element): Element {
  const all = seriesIn(child(child(child(space, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion')),
    shown = shownSeries(all)
  if (shown.size === all.length) return space
  const used = new Set([...shown.keys()].map((e) => attribute(child(e, 'cx:dataId'), 'val'))),
    region = (e: Element): Element => replaced(e, 'cx:series', (s) => [shown.get(s) ?? []].flat())
  const data = (e: Element): Element => {
    const left = replaced(e, 'cx:data', (d) => (used.has(attribute(d, 'id')) ? [d] : []))
    return child(left, 'cx:data') !== undefined
      ? left
      : withChildren(left, [
          ...left.children,
          element('cx:data', { id: 0 }, [element('cx:numDim', { type: 'val' }, [element('cx:lvl', { ptCount: 0 })])]),
        ])
  }
  return replaced(
    replaced(space, 'cx:chartData', (e) => [data(e)]),
    'cx:chart',
    (chart) => [replaced(chart, 'cx:plotArea', (area) => [replaced(area, 'cx:plotAreaRegion', (e) => [region(e)])])],
  )
}
