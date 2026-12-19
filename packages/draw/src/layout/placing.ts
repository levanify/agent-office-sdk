import { child, numberAt, type Element } from '@office/ooxml'
import type { Frame, Matrix } from '../model/drawing.ts'
import { cosine, sine, turned } from './turning.ts'

export interface Placement extends Frame { readonly rotation: number; readonly flipH: boolean; readonly flipV: boolean }
export interface GroupPlacement extends Placement { readonly inner: Frame }

const perPoint = 12_700
const on = (e: Element | undefined, name: string): boolean => e?.attributes[name] === '1' || e?.attributes[name] === 'true'
const points = (e: Element | undefined, name: string): number => (numberAt(e, name) ?? 0) / perPoint
export const upright = (degrees: number): number => ((degrees % 360) + 360) % 360
export const placedIn = (e: Element | undefined, frame: Frame): Placement => ({ ...frame, rotation: upright((numberAt(e, 'rot') ?? 0) / 60_000), flipH: on(e, 'flipH'), flipV: on(e, 'flipV') })
export function readPlacement(e: Element | undefined): Placement {
  const from = child(e, 'a:off'), size = child(e, 'a:ext')
  return placedIn(e, { x: points(from, 'x'), y: points(from, 'y'), width: points(size, 'cx'), height: points(size, 'cy') })
}
export function asGroup(e: Element | undefined, outer: Placement): GroupPlacement {
  const from = child(e, 'a:chOff'), size = child(e, 'a:chExt')
  return { ...outer, inner: from === undefined || size === undefined ? outer : { x: points(from, 'x'), y: points(from, 'y'), width: points(size, 'cx'), height: points(size, 'cy') } }
}
const scale = (outer: number, inner: number): number => (inner === 0 || outer === 0 ? 1 : outer / inner)
export const lying = (rotation: number): boolean => { const half = upright(rotation) % 180; return half >= 45 && half < 135 }
const middle = (b: Frame): readonly [number, number] => [b.x + b.width / 2, b.y + b.height / 2]
export const centred = (x: number, y: number, width: number, height: number): Frame => ({ x: x - width / 2, y: y - height / 2, width, height })
export function turnedPoint(x: number, y: number, aroundX: number, aroundY: number, degrees: number): readonly [number, number] {
  const c = cosine(degrees), s = sine(degrees), dx = x - aroundX, dy = y - aroundY
  return [aroundX + c * dx - s * dy, aroundY + s * dx + c * dy]
}

export function outOfGroup(shape: Placement, group: GroupPlacement): Placement {
  const sx = scale(group.width, group.inner.width), sy = scale(group.height, group.inner.height), [mx, my] = middle(shape), [gx, gy] = middle(group), side = lying(shape.rotation)
  let x = group.x + (mx - group.inner.x) * sx, y = group.y + (my - group.inner.y) * sy, { rotation } = shape
  if (group.flipH) { x = 2 * gx - x; rotation = -rotation }
  if (group.flipV) { y = 2 * gy - y; rotation = -rotation }
  const [tx, ty] = turnedPoint(x, y, gx, gy, group.rotation)
  return { ...centred(tx, ty, shape.width * (side ? sy : sx), shape.height * (side ? sx : sy)), rotation: upright(rotation + group.rotation), flipH: shape.flipH !== group.flipH, flipV: shape.flipV !== group.flipV }
}
export function intoGroup(shape: Placement, group: GroupPlacement): Placement {
  const sx = scale(group.width, group.inner.width), sy = scale(group.height, group.inner.height), [mx, my] = middle(shape), [gx, gy] = middle(group)
  let [x, y] = turnedPoint(mx, my, gx, gy, -group.rotation), rotation = shape.rotation - group.rotation
  if (group.flipV) { y = 2 * gy - y; rotation = -rotation }
  if (group.flipH) { x = 2 * gx - x; rotation = -rotation }
  const side = lying(rotation)
  return { ...centred(group.inner.x + (x - group.x) / sx, group.inner.y + (y - group.y) / sy, shape.width / (side ? sy : sx), shape.height / (side ? sx : sy)), rotation: upright(rotation), flipH: shape.flipH !== group.flipH, flipV: shape.flipV !== group.flipV }
}

export function matrixOf({ x, y, width, height, rotation, flipH, flipV }: Placement): Matrix {
  const [c, s, , , e, f] = turned(rotation, x + width / 2, y + height / 2), across = flipH ? -1 : 1, down = flipV ? -1 : 1, left = x + (flipH ? width : 0), top = y + (flipV ? height : 0)
  return [c * across, s * across, -s * down, c * down, c * left - s * top + e, s * left + c * top + f]
}
export function uprightWords(frame: Frame, { flipH, flipV, rotation, ...box }: Placement, turn = 0): { readonly frame: Frame; readonly matrix: Matrix } {
  const placed = flipH === flipV ? frame : { ...frame, x: box.width - frame.x - frame.width }
  return { frame: placed, matrix: matrixOf({ ...box, rotation: rotation + turn + (flipV ? 180 : 0), flipH: false, flipV: false }) }
}
