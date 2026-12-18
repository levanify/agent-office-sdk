import { endsOf } from '../model/moving.ts'
import { around, outline, turnedPoint, type ShapePosition } from '../model/position.ts'
import type { ShapeSpot } from './page-drawings.ts'
import { corners, type Corner, type Held, type Point } from './states/dragging.ts'

export interface Handle { readonly held: Held; readonly at: Point; readonly turned: number }
export const turnReach = 26
const shares: Readonly<Record<Corner, readonly [number, number]>> = { nw: [0, 0], n: [0.5, 0], ne: [1, 0], e: [1, 0.5], se: [1, 1], s: [0.5, 1], sw: [0, 1], w: [0, 0.5] }
export const shareOf = (corner: Corner): readonly [number, number] => shares[corner]
export function frameOf(spots: readonly ShapeSpot[]): ShapePosition | undefined {
  const [first] = spots
  if (first === undefined) return undefined
  return spots.length === 1 ? { ...first.position, flipH: false, flipV: false } : { ...around(spots.map((s) => outline(s.position))), rotation: 0, flipH: false, flipV: false }
}
const on = ({ x, y, width, height, rotation }: ShapePosition, across: number, down: number, beyond = 0): Point => {
  const [px, py] = turnedPoint(x + width * across, y + height * down - beyond, x + width / 2, y + height / 2, rotation)
  return { x: px, y: py }
}
export function handlesOf(spots: readonly ShapeSpot[], scale: number): readonly Handle[] {
  const frame = frameOf(spots), [only] = spots
  if (frame === undefined || only === undefined || spots.some((s) => s.still && !s.sizes || s.kind === 'kept')) return []
  if (spots.length === 1 && only.kind === 'line') { const [a, b] = endsOf(only.position); return [{ held: { kind: 'end', end: 'start' }, at: { x: a[0], y: a[1] }, turned: 0 }, { held: { kind: 'end', end: 'end' }, at: { x: b[0], y: b[1] }, turned: 0 }] }
  const wide = frame.width * scale, high = frame.height * scale
  const sized = !spots.every((s) => s.sizes) ? [] : corners.filter((c) => (c === 'n' || c === 's' ? wide >= 30 : c === 'e' || c === 'w' ? high >= 30 : true)).map((corner): Handle => { const [across, down] = shares[corner]; return { held: { kind: 'size', corner }, at: on(frame, across, down), turned: frame.rotation } })
  return spots.every((s) => s.turns) ? [...sized, { held: { kind: 'turn' }, at: on(frame, 0.5, 0, turnReach / scale), turned: frame.rotation }] : sized
}
export const cropHandles = (frame: ShapePosition): readonly Handle[] => corners.map((corner) => { const [across, down] = shares[corner]; return { held: { kind: 'crop', corner }, at: on(frame, across, down), turned: frame.rotation } })
export function handleAt(handles: readonly Handle[], point: Point, reach: number): Handle | undefined {
  return handles.map((h) => ({ h, far: Math.hypot(h.at.x - point.x, h.at.y - point.y) })).filter(({ far }) => far <= reach).sort((a, b) => a.far - b.far)[0]?.h
}
const ways = ['n', 'ne', 'e', 'se', 's', 'sw', 'w', 'nw'] as const, cursors = ['ns-resize', 'nesw-resize', 'ew-resize', 'nwse-resize'] as const
export function cursorFor({ held, turned }: Handle): string {
  if (held.kind === 'turn') return 'grab'
  if (held.kind !== 'size' && held.kind !== 'crop') return 'crosshair'
  return cursors[((ways.indexOf(held.corner) + Math.round(turned / 45)) % 4 + 4) % 4] ?? 'move'
}
