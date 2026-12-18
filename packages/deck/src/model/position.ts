import { cosine, sine } from '@office/draw'
import { child, element, numberAt, withAttributes, withChild, type Element } from '@office/ooxml'
import { toPoints, toUnits } from './ids.ts'
import { firstIn, lookOf, type Chain } from './inherit.ts'
import { order } from './order.data.ts'

export interface Box { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export interface ShapePosition extends Box { readonly rotation: number; readonly flipH: boolean; readonly flipV: boolean }
export interface GroupPosition extends ShapePosition { readonly inner: Box }

export const transformOf = (shape: Element): Element | undefined => (shape.name === 'p:graphicFrame' ? child(shape, 'p:xfrm') : child(lookOf(shape), 'a:xfrm'))
const on = (e: Element, name: string): boolean => e.attributes[name] === '1' || e.attributes[name] === 'true'
const points = (e: Element | undefined, name: string): number => toPoints(numberAt(e, name) ?? 0)
const upright = (degrees: number): number => ((degrees % 360) + 360) % 360
export const plain = (box: Box): ShapePosition => ({ ...box, rotation: 0, flipH: false, flipV: false })
export function readTransform(e: Element): ShapePosition {
  const from = child(e, 'a:off'), size = child(e, 'a:ext')
  return { x: points(from, 'x'), y: points(from, 'y'), width: points(size, 'cx'), height: points(size, 'cy'), rotation: upright((numberAt(e, 'rot') ?? 0) / 60_000), flipH: on(e, 'flipH'), flipV: on(e, 'flipV') }
}
export const positionIn = (chain: Chain): ShapePosition | undefined => { const e = firstIn(chain, transformOf); return e === undefined ? undefined : readTransform(e) }
export function groupPosition(group: Element): GroupPosition {
  const e = transformOf(group)
  if (e === undefined) return { ...plain({ x: 0, y: 0, width: 0, height: 0 }), inner: { x: 0, y: 0, width: 0, height: 0 } }
  const outer = readTransform(e), from = child(e, 'a:chOff'), size = child(e, 'a:chExt')
  return { ...outer, inner: from === undefined || size === undefined ? outer : { x: points(from, 'x'), y: points(from, 'y'), width: points(size, 'cx'), height: points(size, 'cy') } }
}
const scale = (outer: number, inner: number): number => (inner === 0 || outer === 0 ? 1 : outer / inner)
const lying = (rotation: number): boolean => { const half = upright(rotation) % 180; return half >= 45 && half < 135 }
const middle = (b: Box): readonly [number, number] => [b.x + b.width / 2, b.y + b.height / 2]
const centred = (x: number, y: number, width: number, height: number): Box => ({ x: x - width / 2, y: y - height / 2, width, height })
export function turnedPoint(x: number, y: number, aroundX: number, aroundY: number, degrees: number): readonly [number, number] {
  const c = cosine(degrees), s = sine(degrees), dx = x - aroundX, dy = y - aroundY
  return [aroundX + c * dx - s * dy, aroundY + s * dx + c * dy]
}

export function outOfGroup(shape: ShapePosition, group: GroupPosition): ShapePosition {
  const sx = scale(group.width, group.inner.width), sy = scale(group.height, group.inner.height), [mx, my] = middle(shape), [gx, gy] = middle(group), side = lying(shape.rotation)
  let x = group.x + (mx - group.inner.x) * sx, y = group.y + (my - group.inner.y) * sy, { rotation } = shape
  if (group.flipH) { x = 2 * gx - x; rotation = -rotation }
  if (group.flipV) { y = 2 * gy - y; rotation = -rotation }
  const [tx, ty] = turnedPoint(x, y, gx, gy, group.rotation)
  return { ...centred(tx, ty, shape.width * (side ? sy : sx), shape.height * (side ? sx : sy)), rotation: upright(rotation + group.rotation), flipH: shape.flipH !== group.flipH, flipV: shape.flipV !== group.flipV }
}
export function intoGroup(shape: ShapePosition, group: GroupPosition): ShapePosition {
  const sx = scale(group.width, group.inner.width), sy = scale(group.height, group.inner.height), [mx, my] = middle(shape), [gx, gy] = middle(group)
  let [x, y] = turnedPoint(mx, my, gx, gy, -group.rotation), rotation = shape.rotation - group.rotation
  if (group.flipV) { y = 2 * gy - y; rotation = -rotation }
  if (group.flipH) { x = 2 * gx - x; rotation = -rotation }
  const side = lying(rotation)
  return { ...centred(group.inner.x + (x - group.x) / sx, group.inner.y + (y - group.y) / sy, shape.width / (side ? sy : sx), shape.height / (side ? sx : sy)), rotation: upright(rotation), flipH: shape.flipH !== group.flipH, flipV: shape.flipV !== group.flipV }
}
export const onSlide = (shape: ShapePosition, groups: readonly Element[]): ShapePosition => [...groups].reverse().reduce<ShapePosition>((b, g) => outOfGroup(b, groupPosition(g)), shape)
export const withinGroups = (shape: ShapePosition, groups: readonly Element[]): ShapePosition => groups.reduce<ShapePosition>((b, g) => intoGroup(b, groupPosition(g)), shape)

export function withPosition(before: Element | undefined, name: 'a:xfrm' | 'p:xfrm', next: ShapePosition, inner?: Box): Element {
  const sequence = [...order.position, 'a:chOff', 'a:chExt'], turn = Math.round(upright(next.rotation) * 60_000) % 21_600_000
  const turned = withAttributes(before ?? element(name), { rot: turn === 0 ? undefined : turn, flipH: next.flipH ? '1' : undefined, flipV: next.flipV ? '1' : undefined })
  const put = (e: Element, offset: string, size: string, box: Box): Element => withChild(withChild(e, element(offset, { x: toUnits(box.x), y: toUnits(box.y) }), sequence), element(size, { cx: Math.max(0, toUnits(box.width)), cy: Math.max(0, toUnits(box.height)) }), sequence)
  const placed = put(turned, 'a:off', 'a:ext', next)
  return inner === undefined ? placed : put(placed, 'a:chOff', 'a:chExt', inner)
}
export const transformName = (shape: Element): 'a:xfrm' | 'p:xfrm' => (shape.name === 'p:graphicFrame' ? 'p:xfrm' : 'a:xfrm')
export function around(boxes: readonly Box[]): Box {
  const x = Math.min(...boxes.map((b) => b.x)), y = Math.min(...boxes.map((b) => b.y))
  return { x, y, width: Math.max(...boxes.map((b) => b.x + b.width)) - x, height: Math.max(...boxes.map((b) => b.y + b.height)) - y }
}
export function outline(shape: ShapePosition): Box {
  if (shape.rotation === 0) return shape
  const [mx, my] = middle(shape), c = Math.abs(cosine(shape.rotation)), s = Math.abs(sine(shape.rotation))
  return centred(mx, my, shape.width * c + shape.height * s, shape.width * s + shape.height * c)
}
