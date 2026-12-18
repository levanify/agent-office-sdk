import { turnedPoint, type ShapePosition } from '../model/position.ts'
import { endsOf } from '../model/moving.ts'
import type { ShapeSpot, SlidePage } from './page-drawings.ts'
import type { Point } from './states/dragging.ts'

export function insideOf(position: ShapePosition, { x, y }: Point): Point {
  const mx = position.x + position.width / 2, my = position.y + position.height / 2, [px, py] = turnedPoint(x, y, mx, my, -position.rotation)
  return { x: px - position.x, y: py - position.y }
}
const toLine = ({ x, y }: Point, [ax, ay]: readonly [number, number], [bx, by]: readonly [number, number]): number => {
  const dx = bx - ax, dy = by - ay, long = dx * dx + dy * dy, t = long === 0 ? 0 : Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / long))
  return Math.hypot(x - ax - t * dx, y - ay - t * dy)
}
const hasWords = (spot: ShapeSpot): boolean => spot.drawn?.text?.paragraphs.some((p) => p.runs.some((r) => r.text !== '')) === true
export function touches(spot: ShapeSpot, point: Point, slack: number): boolean {
  const { position } = spot
  if (spot.kind === 'group') return false
  if (spot.kind === 'line') { const [a, b] = endsOf(position); return toLine(point, a, b) <= slack }
  const { x, y } = insideOf(position, point), { width, height } = position, near = x >= -slack && y >= -slack && x <= width + slack && y <= height + slack
  if (!near) return false
  return spot.solid || hasWords(spot) || spot.drawn?.text !== undefined && spot.kind === 'text' || x <= slack || y <= slack || x >= width - slack || y >= height - slack
}
export const shapeAtPoint = ({ spots }: SlidePage, point: Point, slack: number): ShapeSpot | undefined => spots.findLast((s) => touches(s, point, slack))
export function boxAtPoint({ spots }: SlidePage, point: Point): ShapeSpot | undefined {
  return spots.findLast((s) => { if (s.kind === 'group' || s.kind === 'line') return false; const { x, y } = insideOf(s.position, point); return x >= 0 && y >= 0 && x <= s.position.width && y <= s.position.height })
}
export const spotOf = (page: SlidePage | undefined, id: string | undefined): ShapeSpot | undefined => page?.spots.find((s) => s.id === id)
export function choiceFor(page: SlidePage, hit: ShapeSpot, chosen: readonly string[], deeper: boolean): string {
  const path = [...hit.groups, hit.id], now = spotOf(page, chosen[0]), around = now === undefined ? [] : now.groups
  let depth = 0
  while (depth < around.length && around[depth] === path[depth]) depth++
  const wanted = depth < around.length ? 0 : depth, at = path[wanted] ?? hit.id
  return deeper && chosen.includes(at) ? path[wanted + 1] ?? at : at
}
export function shapesWithin({ spots }: SlidePage, from: Point, to: Point, seated: readonly string[]): readonly string[] {
  const left = Math.min(from.x, to.x), right = Math.max(from.x, to.x), top = Math.min(from.y, to.y), bottom = Math.max(from.y, to.y)
  return spots.filter((s) => s.groups.length === seated.length && s.groups.every((g, i) => g === seated[i]) && cornersOf(s.position).every(([x, y]) => x >= left && x <= right && y >= top && y <= bottom)).map((s) => s.id)
}
export function cornersOf({ x, y, width, height, rotation }: ShapePosition): readonly (readonly [number, number])[] {
  const mx = x + width / 2, my = y + height / 2
  return ([[x, y], [x + width, y], [x + width, y + height], [x, y + height]] as const).map(([px, py]) => turnedPoint(px, py, mx, my, rotation))
}
export function cellAtPoint(spot: ShapeSpot, { x, y }: Point): NonNullable<NonNullable<ShapeSpot['drawn']>['cells']>[number] | undefined {
  return spot.drawn?.cells?.find(({ frame }) => x >= frame.x && y >= frame.y && x <= frame.x + frame.width && y <= frame.y + frame.height)
}
