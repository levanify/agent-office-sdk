import {
  child,
  childrenOf,
  element,
  elementsOf,
  mapElements,
  numberAt,
  textOf,
  withChildren,
  type Element,
} from '@office/ooxml'
import { readSpot, type Box } from '../model/address.ts'
import type { Scalar } from '../model/cell.ts'

export interface Plotted {
  readonly box: Box
  readonly sheet: string
}
export interface CacheSource {
  readonly stale: (at: Plotted) => boolean
  readonly values: (at: Plotted) => readonly Scalar[]
}
const holders: ReadonlySet<string> = new Set(['c:numRef', 'c:strRef']),
  longest = 100_000
export function plottedIn(text: string): Plotted | undefined {
  const spot = readSpot(text.replace(/^\((.*)\)$/, '$1'))
  return spot?.box === undefined ||
    spot.sheet === undefined ||
    spot.sheet.includes('[') ||
    (spot.box.toRow - spot.box.fromRow + 1) * (spot.box.toColumn - spot.box.fromColumn + 1) > longest
    ? undefined
    : { box: spot.box, sheet: spot.sheet }
}
const shown = (value: Scalar): string =>
  value === null
    ? ''
    : typeof value === 'object'
      ? value.error
      : typeof value === 'boolean'
        ? value
          ? 'TRUE'
          : 'FALSE'
        : String(value)
function freshCache(holder: Element, values: readonly Scalar[]): Element {
  const numbers = holder.name === 'c:numRef',
    name = numbers ? 'c:numCache' : 'c:strCache',
    old = child(holder, name),
    format = child(old, 'c:formatCode'),
    held = new Map(childrenOf(old, 'c:pt').map((p) => [numberAt(p, 'idx'), p]))
  const points = values
    .flatMap((v, idx) => (v === null || (numbers && typeof v !== 'number') ? [] : [{ idx, v }]))
    .map(({ idx, v }) => {
      const p = held.get(idx)
      return p !== undefined && textOf(p) === shown(v) ? p : element('c:pt', { idx }, [element('c:v', {}, [shown(v)])])
    })
  const cache = element(name, {}, [
    numbers ? (format ?? element('c:formatCode', {}, ['General'])) : undefined,
    element('c:ptCount', { val: values.length }),
    ...points,
  ])
  return withChildren(holder, [
    ...elementsOf(holder).filter((c) => c.name === 'c:f'),
    cache,
    ...elementsOf(holder).filter((c) => c.name === 'c:extLst'),
  ])
}
export function refreshed(chart: Element, source: CacheSource): Element {
  const amounts = new Set<Element>()
  return mapElements(chart, (e) => {
    if (e.name === 'c:plus' || e.name === 'c:minus') {
      const reference = child(e, 'c:numRef')
      if (reference !== undefined) amounts.add(reference)
      return e
    }
    if (!holders.has(e.name)) return e
    const at = plottedIn(textOf(child(e, 'c:f')))
    if (at === undefined || !source.stale(at)) return e
    const values = source.values(at)
    return freshCache(e, amounts.has(e) ? values.map((v) => (typeof v === 'number' && v >= 0 ? v : null)) : values)
  })
}
