import { around, outline, type Box } from '../model/position.ts'
import type { SlidePage } from './page-drawings.ts'
import type { Point } from './states/dragging.ts'

export interface GuideLine { readonly axis: 'x' | 'y'; readonly at: number; readonly from: number; readonly to: number }
export interface Stops { readonly x: readonly Stop[]; readonly y: readonly Stop[] }
interface Stop { readonly at: number; readonly from: number; readonly to: number }
export interface Snapped { readonly x: number; readonly y: number; readonly lines: readonly GuideLine[] }
export const margin = 36

export function stopsOf({ spots }: SlidePage, size: { readonly width: number; readonly height: number }, moving: ReadonlySet<string>): Stops {
  const still = spots.filter((s) => s.kind !== 'line' && !moving.has(s.id) && !s.groups.some((g) => moving.has(g))).map((s) => outline(s.position)), { width, height } = size
  const whole = (at: number, to: number): Stop => ({ at, from: 0, to })
  const x = still.flatMap((b) => [b.x, b.x + b.width / 2, b.x + b.width].map((at): Stop => ({ at, from: b.y, to: b.y + b.height }))), y = still.flatMap((b) => [b.y, b.y + b.height / 2, b.y + b.height].map((at): Stop => ({ at, from: b.x, to: b.x + b.width })))
  return { x: [...[0, margin, width / 2, width - margin, width].map((at) => whole(at, height)), ...x], y: [...[0, margin, height / 2, height - margin, height].map((at) => whole(at, width)), ...y] }
}
function nearest(stops: readonly Stop[], edges: readonly number[], reach: number): { readonly by: number; readonly stops: readonly Stop[] } {
  let by: number | undefined
  for (const stop of stops) for (const edge of edges) { const off = stop.at - edge; if (Math.abs(off) <= reach && (by === undefined || Math.abs(off) < Math.abs(by) - 1e-6)) by = off }
  return by === undefined ? { by: 0, stops: [] } : { by, stops: stops.filter((s) => edges.some((e) => Math.abs(s.at - e - by) < 0.01)) }
}
const linesFor = (axis: 'x' | 'y', stops: readonly Stop[], from: number, to: number): readonly GuideLine[] => {
  const lines = new Map<number, GuideLine>()
  for (const stop of stops) { const key = Math.round(stop.at * 100), known = lines.get(key); lines.set(key, { axis, at: stop.at, from: Math.min(stop.from, from, known?.from ?? from), to: Math.max(stop.to, to, known?.to ?? to) }) }
  return [...lines.values()]
}
export function snapBox(stops: Stops, box: Box, reach: number): Snapped {
  const across = nearest(stops.x, [box.x, box.x + box.width / 2, box.x + box.width], reach), down = nearest(stops.y, [box.y, box.y + box.height / 2, box.y + box.height], reach), x = box.x + across.by, y = box.y + down.by
  return { x: across.by, y: down.by, lines: [...linesFor('x', across.stops, y, y + box.height), ...linesFor('y', down.stops, x, x + box.width)] }
}
export function snapPoint(stops: Stops, point: Point, reach: number, axes: { readonly x: boolean; readonly y: boolean }): Snapped {
  const across = axes.x ? nearest(stops.x, [point.x], reach) : { by: 0, stops: [] }, down = axes.y ? nearest(stops.y, [point.y], reach) : { by: 0, stops: [] }, x = point.x + across.by, y = point.y + down.by
  return { x: across.by, y: down.by, lines: [...linesFor('x', across.stops, y, y), ...linesFor('y', down.stops, x, x)] }
}
export const unionOf = (boxes: readonly Box[]): Box => around(boxes)
