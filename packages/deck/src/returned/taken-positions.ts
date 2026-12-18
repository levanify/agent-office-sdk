import { child, type Element } from '@office/ooxml'
import { alike } from './same-meaning.ts'
import type { DeckChange } from '../model/changes.ts'
import type { ShapeId, SlideId } from '../model/ids.ts'
import { ownPosition } from '../model/moving.ts'
import { groupPosition, onSlide, transformName, transformOf, turnedPoint, withPosition } from '../model/position.ts'
import { pieceChange } from '../model/shape-changes.ts'
import { everyShape, shapeAt, type Seated } from '../model/shape-tree.ts'
import type { SeenSlide } from './seen-slide.ts'
import type { Precision } from './without-noise.ts'

export interface PlaceOn { readonly on: SeenSlide; readonly seat: Seated }
export interface PlacePair { readonly id: ShapeId; readonly gave: PlaceOn; readonly came: PlaceOn }
const isLine = (e: Element): boolean => e.name === 'p:cxnSp' || child(child(e, 'p:spPr'), 'a:prstGeom')?.attributes['prst'] === 'line'
const growsWithWords = (e: Element): boolean => child(child(child(e, 'p:txBody'), 'a:bodyPr'), 'a:spAutoFit') !== undefined
const isGroup = (e: Element): boolean => e.name === 'p:grpSp'
const shownAt = ({ on, seat }: PlaceOn, hasWidth: boolean, hasHeight: boolean): unknown => {
  const own = ownPosition(on.around, seat.element)
  if (own === undefined) return undefined
  const { x, y, width, height, rotation, flipH, flipV } = onSlide(own, seat.groups)
  return [x, y, hasWidth ? width : 0, hasHeight ? height : 0, rotation > 359.97 ? rotation - 360 : rotation, flipH, flipV]
}
const asWritten = ({ on, seat }: PlaceOn): unknown => [ownPosition(on.around, seat.element), isGroup(seat.element) ? groupPosition(seat.element).inner : undefined]

function endsOf({ on, seat }: PlaceOn): unknown {
  const own = ownPosition(on.around, seat.element)
  if (own === undefined) return undefined
  const { x, y, width, height, rotation, flipH, flipV } = onSlide(own, seat.groups), middleX = x + width / 2, middleY = y + height / 2, left = flipH ? x + width : x, top = flipV ? y + height : y
  return [turnedPoint(left, top, middleX, middleY, rotation), turnedPoint(2 * middleX - left, 2 * middleY - top, middleX, middleY, rotation)]
}
export function looksMoved({ gave, came }: PlacePair, { keepsItAll, by }: Precision): boolean {
  const { name } = gave.seat.element, hasWidth = keepsItAll || name !== 'p:graphicFrame', hasHeight = keepsItAll || hasWidth && !growsWithWords(gave.seat.element)
  if (!keepsItAll && isGroup(gave.seat.element)) return false
  const near = by * (gave.seat.groups.length > 0 ? 4 : 2)
  return !alike(shownAt(gave, hasWidth, hasHeight), shownAt(came, hasWidth, hasHeight), near) && (keepsItAll || !isLine(gave.seat.element) || !alike(endsOf(gave), endsOf(came), near))
}
export function placeChange(slide: SlideId, mine: Element, { id, gave, came }: PlacePair, always = false): readonly DeckChange[] {
  const next = ownPosition(came.on.around, came.seat.element), shown = came.seat.element.name === 'mc:AlternateContent' || mine.name === 'mc:AlternateContent'
  if (next === undefined || shown || !always && alike(asWritten(gave), asWritten(came), 0.0001)) return []
  const inner = isGroup(mine) && isGroup(came.seat.element) && child(transformOf(came.seat.element), 'a:chOff') !== undefined ? groupPosition(came.seat.element).inner : undefined
  return [pieceChange(slide, id, 'position', withPosition(transformOf(mine), transformName(mine), next, inner))]
}
export function movedPlaces(slide: SlideId, tree: Element, pairs: readonly PlacePair[], precision: Precision): readonly (readonly DeckChange[])[] {
  const tops = new Map(everyShape(tree).map((s) => [s.id, s.groups[0] === undefined ? s.id : everyShape(tree).find((g) => g.element === s.groups[0])?.id ?? s.id]))
  const changeOf = (pair: PlacePair): readonly DeckChange[] => { const mine = shapeAt(tree, pair.id); return mine === undefined ? [] : placeChange(slide, mine, pair) }
  return [...Map.groupBy(pairs, (p) => tops.get(p.id) ?? p.id).values()].flatMap((unit) => {
    const changes = unit.some((p) => looksMoved(p, precision)) ? unit.flatMap(changeOf) : []
    return changes.length === 0 ? [] : [changes]
  })
}
