import { element, type Element } from '@office/ooxml'
import { each, ids, numberIn, type OldProperties } from './ppt-properties.ts'

type Point = readonly [number, number]
const mostPoints = 20_000,
  formula = -2_000_000_000
function listOf(data: DataView | undefined, read: (at: number, size: number) => Point): readonly Point[] {
  if (data === undefined || data.byteLength < 6) return []
  const size = each(data, 0),
    count = Math.min(mostPoints, data.getUint16(0, true))
  return Array.from({ length: count }, (_, i) => 6 + i * size).flatMap((at) =>
    size > 0 && at + size <= data.byteLength ? [read(at, size)] : [],
  )
}
const bounded = (n: number): number => Math.max(-27_273_042_329_600, Math.min(27_273_042_316_900, n))
export function outlinePath(own: OldProperties): Element | undefined {
  const points = own.lists.get(ids.points),
    segments = own.lists.get(ids.segments)
  const all = listOf(points, (at, size) =>
      size === 8
        ? [points?.getInt32(at, true) ?? 0, points?.getInt32(at + 4, true) ?? 0]
        : [points?.getInt16(at, true) ?? 0, points?.getInt16(at + 2, true) ?? 0],
    ),
    moves = listOf(segments, (at) => [segments?.getUint16(at, true) ?? 0, 0]).map(([code]) => code)
  if (all.length < 2 || all.some((point) => point.some((n) => n < formula))) return undefined
  const side = (id: number, usual: number): number => (numberIn([own], id) ?? usual) | 0,
    left = side(ids.geoLeft, 0),
    top = side(ids.geoTop, 0),
    width = side(ids.geoRight, 21_600) - left,
    height = side(ids.geoBottom, 21_600) - top
  if (width <= 0 || height <= 0) return undefined
  let next = 0
  const take = (count: number): readonly Element[] | undefined => {
    const taken = all.slice(next, next + count)
    next += count
    return taken.length < count
      ? undefined
      : taken.map(([x, y]) => element('a:pt', { x: bounded(x - left), y: bounded(y - top) }))
  }
  const steps: Element[] = [],
    put = (name: string, count: number): void => {
      const at = take(count)
      if (at !== undefined) steps.push(element(name, {}, at))
    }
  if (moves.length === 0) {
    put('a:moveTo', 1)
    while (next < all.length) put('a:lnTo', 1)
  }
  for (const code of moves) {
    const kind = code >>> 13,
      count = code & 0x1fff
    if (kind === 2) put('a:moveTo', 1)
    else if (kind === 0) for (let i = 0; i < Math.max(1, count) && next < all.length; i++) put('a:lnTo', 1)
    else if (kind === 1) for (let i = 0; i < Math.max(1, count) && next < all.length; i++) put('a:cubicBezTo', 3)
    else if (kind === 3) steps.push(element('a:close'))
    else if (kind === 4) break
  }
  if (steps[0]?.name !== 'a:moveTo' || steps.length < 2) return undefined
  return element('a:custGeom', {}, [
    ...['a:avLst', 'a:gdLst', 'a:ahLst', 'a:cxnLst'].map((name) => element(name)),
    element('a:rect', { l: '0', t: '0', r: 'r', b: 'b' }),
    element('a:pathLst', {}, [element('a:path', { w: width, h: height }, steps)]),
  ])
}
