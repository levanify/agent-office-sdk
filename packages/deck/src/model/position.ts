import {
  asGroup,
  centred,
  cosine,
  intoGroup,
  outOfGroup,
  readPlacement,
  sine,
  upright,
  type Frame,
  type GroupPlacement,
  type Placement,
} from '@office/draw'
import { child, element, withAttributes, withChild, type Element } from '@office/ooxml'
import { toUnits } from './ids.ts'
import { firstIn, lookOf, type Chain } from './inherit.ts'
import { order } from './order.data.ts'
import { shownChoice } from './shape-tree.ts'

export {
  intoGroup,
  outOfGroup,
  readPlacement as readTransform,
  turnedPoint,
  type Frame as Box,
  type GroupPlacement as GroupPosition,
  type Placement as ShapePosition,
} from '@office/draw'

export function transformOf(shape: Element): Element | undefined {
  if (shape.name === 'mc:AlternateContent') {
    const shown = shownChoice(shape)
    return shown === undefined || shown === shape ? undefined : transformOf(shown)
  }
  return shape.name === 'p:graphicFrame' ? child(shape, 'p:xfrm') : child(lookOf(shape), 'a:xfrm')
}
export const plain = (box: Frame): Placement => ({ ...box, rotation: 0, flipH: false, flipV: false })
export const positionIn = (chain: Chain): Placement | undefined => {
  const e = firstIn(chain, transformOf)
  return e === undefined ? undefined : readPlacement(e)
}
export const groupPosition = (group: Element): GroupPlacement => {
  const e = transformOf(group)
  return asGroup(e, readPlacement(e))
}
export const onSlide = (shape: Placement, groups: readonly Element[]): Placement =>
  [...groups].reverse().reduce<Placement>((b, g) => outOfGroup(b, groupPosition(g)), shape)
export const withinGroups = (shape: Placement, groups: readonly Element[]): Placement =>
  groups.reduce<Placement>((b, g) => intoGroup(b, groupPosition(g)), shape)

export function withPosition(
  before: Element | undefined,
  name: 'a:xfrm' | 'p:xfrm',
  next: Placement,
  inner?: Frame,
): Element {
  const sequence = [...order.position, 'a:chOff', 'a:chExt'],
    turn = Math.round(upright(next.rotation) * 60_000) % 21_600_000
  const turned = withAttributes(before ?? element(name), {
    rot: turn === 0 ? undefined : turn,
    flipH: next.flipH ? '1' : undefined,
    flipV: next.flipV ? '1' : undefined,
  })
  const put = (e: Element, offset: string, size: string, box: Frame): Element =>
    withChild(
      withChild(e, element(offset, { x: toUnits(box.x), y: toUnits(box.y) }), sequence),
      element(size, { cx: Math.max(0, toUnits(box.width)), cy: Math.max(0, toUnits(box.height)) }),
      sequence,
    )
  const placed = put(turned, 'a:off', 'a:ext', next)
  return inner === undefined ? placed : put(placed, 'a:chOff', 'a:chExt', inner)
}
export const transformName = (shape: Element): 'a:xfrm' | 'p:xfrm' =>
  shape.name === 'p:graphicFrame' ? 'p:xfrm' : 'a:xfrm'
export function around(boxes: readonly Frame[]): Frame {
  const x = Math.min(...boxes.map((b) => b.x)),
    y = Math.min(...boxes.map((b) => b.y))
  return {
    x,
    y,
    width: Math.max(...boxes.map((b) => b.x + b.width)) - x,
    height: Math.max(...boxes.map((b) => b.y + b.height)) - y,
  }
}
export function outline(shape: Placement): Frame {
  if (shape.rotation === 0) return shape
  const c = Math.abs(cosine(shape.rotation)),
    s = Math.abs(sine(shape.rotation))
  return centred(
    shape.x + shape.width / 2,
    shape.y + shape.height / 2,
    shape.width * c + shape.height * s,
    shape.width * s + shape.height * c,
  )
}
