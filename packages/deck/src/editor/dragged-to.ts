import type { RawEdit } from '@office/core'
import { between, endsOf } from '../model/moving.ts'
import { outline, turnedPoint, type Box, type ShapePosition } from '../model/position.ts'
import { columnWidths, rowHeights } from '../model/table-size.ts'
import { cropOf, type Crop } from '../model/picture.ts'
import type { Element } from '@office/ooxml'
import { snapBox, snapPoint, unionOf, type GuideLine, type Stops } from './guides.ts'
import { frameOf, shareOf } from './handles.ts'
import { inUnit, type LengthUnit } from './lengths.ts'
import type { ShapeSpot } from './page-drawings.ts'
import { copyShapes, cropPicture, hundredth, setPosition, setTableLayout } from './raw-edits.ts'
import type { Dragging, Held, Point } from './states/dragging.ts'

export interface DragGround { readonly slide: string; readonly spots: readonly ShapeSpot[]; readonly stops: Stops; readonly reach: number; readonly unit: LengthUnit; readonly table?: Element | undefined; readonly picture?: Element | undefined }
export interface Dragged { readonly edits: readonly RawEdit[]; readonly says: string; readonly lines: readonly GuideLine[]; readonly copyBy?: Point; readonly frame?: ShapePosition; readonly words?: string }
const least = 4, upright = (degrees: number): number => ((degrees % 360) + 360) % 360
const at = (slide: string, spot: ShapeSpot): string => `${slide}/${spot.id}`
const place = ({ x, y, width, height, rotation, flipH, flipV }: ShapePosition): ShapePosition => ({ x, y, width, height, rotation, flipH, flipV })

export function straight({ from, to }: Pick<Dragging, 'from' | 'to'>): Point {
  const x = to.x - from.x, y = to.y - from.y
  return Math.abs(x) >= Math.abs(y) ? { x, y: 0 } : { x: 0, y }
}
function moved(drag: Dragging, { slide, spots, stops, reach, unit }: DragGround): Dragged {
  const frame = frameOf(spots), by = drag.keep ? straight(drag) : { x: drag.to.x - drag.from.x, y: drag.to.y - drag.from.y }
  if (frame === undefined) return { edits: [], says: '', lines: [] }
  const box = outline(frame), snap = drag.free ? { x: 0, y: 0, lines: [] } : snapBox(stops, { ...box, x: box.x + by.x, y: box.y + by.y }, reach), x = hundredth(by.x + (drag.keep && by.x === 0 ? 0 : snap.x)), y = hundredth(by.y + (drag.keep && by.y === 0 ? 0 : snap.y))
  const ids = spots.map((s) => at(slide, s)), words = `${inUnit(box.x + x, unit)}, ${inUnit(box.y + y, unit)} ${unit.sign}`
  if (x === 0 && y === 0) return { edits: [], says: '', lines: snap.lines, words }
  return drag.centred ? { edits: [copyShapes(ids, slide, { moveX: x, moveY: y })], says: 'Copy', lines: snap.lines, copyBy: { x, y }, words } : { edits: [setPosition(ids, { moveX: x, moveY: y })], says: 'Move', lines: snap.lines, words }
}
export function sizedFrame(frame: ShapePosition, corner: Extract<Held, { readonly kind: 'size' }>['corner'], by: Point, how: { readonly ratio: boolean; readonly centred: boolean }): ShapePosition {
  const [ax, ay] = shareOf(corner), [lx, ly] = turnedPoint(by.x, by.y, 0, 0, -frame.rotation), twice = how.centred ? 2 : 1, wayX = ax * 2 - 1, wayY = ay * 2 - 1
  let width = Math.max(least, frame.width + lx * wayX * twice), height = Math.max(least, frame.height + ly * wayY * twice)
  if (how.ratio && frame.width > 0 && frame.height > 0) {
    const across = width / frame.width, down = height / frame.height, scale = wayX === 0 ? down : wayY === 0 ? across : Math.max(across, down)
    width = frame.width * scale
    height = frame.height * scale
  }
  if (how.centred) return { ...frame, x: frame.x + (frame.width - width) / 2, y: frame.y + (frame.height - height) / 2, width, height }
  const mx = frame.x + frame.width / 2, my = frame.y + frame.height / 2, [sx, sy] = turnedPoint(frame.x + frame.width * (1 - ax), frame.y + frame.height * (1 - ay), mx, my, frame.rotation), [cx, cy] = turnedPoint((ax - 0.5) * width, (ay - 0.5) * height, 0, 0, frame.rotation)
  return { ...frame, x: sx + cx - width / 2, y: sy + cy - height / 2, width, height }
}
const lying = (rotation: number): boolean => { const half = upright(rotation) % 180; return half >= 45 && half < 135 }
export function scaledWithin(position: ShapePosition, before: Box, after: Box): ShapePosition {
  const sx = before.width === 0 ? 1 : after.width / before.width, sy = before.height === 0 ? 1 : after.height / before.height, side = lying(position.rotation), width = position.width * (side ? sy : sx), height = position.height * (side ? sx : sy)
  return { ...position, x: after.x + (position.x + position.width / 2 - before.x) * sx - width / 2, y: after.y + (position.y + position.height / 2 - before.y) * sy - height / 2, width, height }
}
const same = (a: ShapePosition, b: ShapePosition): boolean => (['x', 'y', 'width', 'height', 'rotation'] as const).every((name) => Math.abs(a[name] - b[name]) < 0.005) && a.flipH === b.flipH && a.flipV === b.flipV
const placing = (slide: string, spots: readonly ShapeSpot[], next: (spot: ShapeSpot) => ShapePosition): readonly RawEdit[] => spots.flatMap((s) => {
  const to = next(s), { rotation, flipH, flipV, ...box } = place(to)
  return same(to, s.position) ? [] : [setPosition([at(slide, s)], { ...box, ...(s.turns && Math.abs(rotation - s.position.rotation) > 0.005 ? { rotation } : {}), ...(flipH === s.position.flipH ? {} : { flipH }), ...(flipV === s.position.flipV ? {} : { flipV }) })]
})
function sized(drag: Dragging, corner: Extract<Held, { readonly kind: 'size' }>['corner'], { slide, spots, stops, reach, unit }: DragGround): Dragged {
  const frame = frameOf(spots), [only] = spots, [ax, ay] = shareOf(corner)
  if (frame === undefined || only === undefined) return { edits: [], says: '', lines: [] }
  const ratio = drag.keep !== (spots.every((s) => s.kind === 'picture') && ax !== 0.5 && ay !== 0.5), how = { ratio, centred: drag.centred }, by = { x: drag.to.x - drag.from.x, y: drag.to.y - drag.from.y }
  let next = sizedFrame(frame, corner, by, how), lines: readonly GuideLine[] = []
  if (!drag.free && frame.rotation === 0) {
    const edge = { x: next.x + next.width * ax, y: next.y + next.height * ay }, snap = snapPoint(stops, edge, reach, { x: ax !== 0.5, y: ay !== 0.5 && (!ratio || ax === 0.5) })
    next = sizedFrame(frame, corner, ratio ? { x: edge.x + snap.x - frame.x - frame.width * ax, y: ax === 0.5 ? edge.y + snap.y - frame.y - frame.height * ay : -1e6 * (ay * 2 - 1) } : { x: by.x + snap.x, y: by.y + snap.y }, how)
    lines = snap.lines
  }
  const whole = next, position = (s: ShapeSpot): ShapePosition => (spots.length === 1 ? { ...whole, flipH: s.position.flipH, flipV: s.position.flipV } : scaledWithin(s.position, frame, whole))
  return { edits: placing(slide, spots, position), says: 'Resize', lines, words: `${inUnit(next.width, unit)} × ${inUnit(next.height, unit)} ${unit.sign}` }
}
function turned(drag: Dragging, { slide, spots }: DragGround): Dragged {
  const frame = frameOf(spots)
  if (frame === undefined) return { edits: [], says: '', lines: [] }
  const mx = frame.x + frame.width / 2, my = frame.y + frame.height / 2, angle = ({ x, y }: Point): number => (Math.atan2(y - my, x - mx) * 180) / Math.PI, wanted = upright(frame.rotation + angle(drag.to) - angle(drag.from)), step = drag.keep ? 15 : 45, close = Math.round(wanted / step) * step
  const rotation = upright(drag.keep || !drag.free && Math.abs(close - wanted) < 2.5 ? close : Math.round(wanted)), by = rotation - frame.rotation
  const next = (s: ShapeSpot): ShapePosition => { const { x, y, width, height } = s.position, [cx, cy] = turnedPoint(x + width / 2, y + height / 2, mx, my, by); return { ...s.position, x: cx - width / 2, y: cy - height / 2, rotation: upright(s.position.rotation + by) } }
  return { edits: placing(slide, spots, next), says: 'Turn', lines: [], words: `${Math.round(rotation)}°` }
}
const onAngle = (from: Point, to: Point): Point => { const long = Math.hypot(to.x - from.x, to.y - from.y), angle = (Math.round((Math.atan2(to.y - from.y, to.x - from.x) * 4) / Math.PI) * Math.PI) / 4; return { x: from.x + Math.cos(angle) * long, y: from.y + Math.sin(angle) * long } }
function endMoved(drag: Dragging, end: 'start' | 'end', { slide, spots, stops, reach }: DragGround): Dragged {
  const [line] = spots
  if (line === undefined) return { edits: [], says: '', lines: [] }
  const ends = endsOf(line.position), still = end === 'start' ? ends[1] : ends[0], fixed = { x: still[0], y: still[1] }, free = drag.keep ? onAngle(fixed, drag.to) : drag.to, snap = drag.free || drag.keep ? { x: 0, y: 0, lines: [] } : snapPoint(stops, free, reach, { x: true, y: true })
  const to = [free.x + snap.x, free.y + snap.y] as const, next = end === 'start' ? between(to, still, line.position.rotation) : between(still, to, line.position.rotation)
  return { edits: placing(slide, [line], () => next), says: 'Move the end of a line', lines: snap.lines }
}
const isLine = (what: string): boolean => /^(line|.*Connector\d)$/.test(what)
export function drawnBox(drag: Dragging, what: string, stops: Stops, reach: number): { readonly position: ShapePosition; readonly lines: readonly GuideLine[] } {
  const first = drag.free ? { x: 0, y: 0, lines: [] } : snapPoint(stops, drag.from, reach, { x: true, y: true }), from = { x: drag.from.x + first.x, y: drag.from.y + first.y }, line = isLine(what)
  if (!drag.began) return { position: { x: from.x, y: from.y, width: what === 'text' ? 240 : 144, height: line ? 0 : what === 'text' ? 36 : 90, rotation: 0, flipH: false, flipV: false }, lines: [] }
  const snap = drag.free ? { x: 0, y: 0, lines: [] } : snapPoint(stops, drag.to, reach, { x: true, y: true }), raw = { x: drag.to.x + snap.x, y: drag.to.y + snap.y }, side = Math.max(Math.abs(raw.x - from.x), Math.abs(raw.y - from.y))
  const to = !drag.keep ? raw : line ? onAngle(from, raw) : { x: from.x + Math.sign(raw.x - from.x) * side, y: from.y + Math.sign(raw.y - from.y) * side }, width = Math.abs(to.x - from.x), height = Math.abs(to.y - from.y)
  return { position: { x: Math.min(from.x, to.x), y: Math.min(from.y, to.y), width, height: what === 'text' ? Math.max(height, 24) : height, rotation: 0, flipH: line && to.x < from.x, flipV: line && to.y < from.y }, lines: snap.lines }
}
export function croppedShares(drag: Dragging, corner: Extract<Held, { readonly kind: 'crop' }>['corner'], position: ShapePosition, before: Crop): Crop {
  const [ax, ay] = shareOf(corner), [lx, ly] = turnedPoint(drag.to.x - drag.from.x, drag.to.y - drag.from.y, 0, 0, -position.rotation), wide = position.width / (1 - before.left - before.right), high = position.height / (1 - before.top - before.bottom), most = 0.95
  const left = (ax === 0) !== position.flipH, top = (ay === 0) !== position.flipV, byX = ax === 0.5 ? 0 : (ax === 0 ? lx : -lx) / wide, byY = ay === 0.5 ? 0 : (ay === 0 ? ly : -ly) / high, within = (n: number, other: number): number => Math.round(Math.max(Math.min(0, n < 0 ? 0 : n), Math.min(n, most - other)) * 10_000) / 10_000
  return { left: left && ax !== 0.5 ? within(before.left + byX, before.right) : before.left, right: !left && ax !== 0.5 ? within(before.right + byX, before.left) : before.right, top: top && ay !== 0.5 ? within(before.top + byY, before.bottom) : before.top, bottom: !top && ay !== 0.5 ? within(before.bottom + byY, before.top) : before.bottom }
}
function lineMoved(drag: Dragging, held: Extract<Held, { readonly kind: 'line' }>, { slide, table, unit }: DragGround): Dragged {
  if (table === undefined) return { edits: [], says: '', lines: [] }
  const columns = held.of === 'columns', sizes = columns ? columnWidths(table) : rowHeights(table), by = columns ? drag.to.x - drag.from.x : drag.to.y - drag.from.y, now = sizes[held.index] ?? 0, beside = sizes[held.index + 1], within = Math.max(8 - now, beside === undefined || !columns ? by : Math.min(by, beside - 8))
  const next = sizes.map((size, i) => hundredth(i === held.index ? size + within : columns && i === held.index + 1 ? size - within : size))
  return { edits: Math.abs(within) < 0.01 ? [] : [setTableLayout(`${slide}/${held.table}`, columns ? { columnWidths: next, mayBeWider: true } : { rowHeights: next })], says: columns ? 'Column width' : 'Row height', lines: [], words: `${inUnit(now + within, unit)} ${unit.sign}` }
}
export function draggedTo(drag: Dragging, ground: DragGround): Dragged {
  const nothing: Dragged = { edits: [], says: '', lines: [] }, { held } = drag
  if (!drag.began) return nothing
  switch (held.kind) {
    case 'move': return moved(drag, ground)
    case 'size': return sized(drag, held.corner, ground)
    case 'turn': return turned(drag, ground)
    case 'end': return endMoved(drag, held.end, ground)
    case 'line': return lineMoved(drag, held, ground)
    case 'crop': {
      const [spot] = ground.spots
      return spot === undefined ? nothing : { edits: [cropPicture(at(ground.slide, spot), croppedShares(drag, held.corner, spot.position, cropOf(ground.picture)))], says: 'Crop', lines: [] }
    }
    case 'around': case 'draw': case 'cells': return nothing
  }
}
export const unionBox = (spots: readonly ShapeSpot[]): Box | undefined => (spots.length === 0 ? undefined : unionOf(spots.map((s) => outline(s.position))))
