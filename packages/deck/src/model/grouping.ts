import { refuse, type Context, type NonEmpty, type Refusal } from '@office/core'
import { child, element, elementsOf, isElement, withChildren, type Element } from '@office/ooxml'
import { buildsWithout } from './builds.ts'
import type { DeckChange } from './changes.ts'
import type { SlideId } from './ids.ts'
import type { Surroundings } from './inherit.ts'
import { isLocked } from './locks.ts'
import { ownPosition, positioned } from './moving.ts'
import { newGroup } from './new-shape.ts'
import { keptXml } from './parts.ts'
import { around, groupPosition, outline, outOfGroup, plain, transformOf } from './position.ts'
import { pieceChange } from './shape-changes.ts'
import { everyShape, freeName, numberFor, idOfShape, numberOfShape, shapeElements } from './shape-tree.ts'
import { placeholderOf, type ShapeView } from './shapes.ts'
import { newShapeId } from './targets.ts'
import { withoutShapes, timingOf } from './timing.ts'

export const fillNames: readonly string[] = [
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
]
export function timingChange(slide: SlideId, tree: Element, gone: ReadonlySet<string>): readonly DeckChange[] {
  const before = timingOf(tree),
    pruned = before === undefined ? undefined : withoutShapes(before, gone)
  if (pruned === before) return []
  const after = buildsWithout(tree, gone) ?? pruned
  return [{ kind: 'slidePiece', slide, piece: 'timing', xml: keptXml(element('piece', {}, [after])) }]
}
export function grouped(
  slide: SlideId,
  surround: Surroundings,
  shapes: NonEmpty<ShapeView>,
  context: Pick<Context, 'ids'>,
): readonly DeckChange[] | Refusal<'invalid'> {
  if (shapes.length < 2) return refuse('invalid', 'A group needs at least two shapes')
  const { group } = shapes[0].seat
  if (shapes.some((s) => s.seat.group !== group)) return refuse('invalid', 'Those shapes are in different groups')
  const layoutBox = shapes.find((s) => placeholderOf(s.element) !== undefined),
    fixed = shapes.find(
      (s) =>
        s.kind === 'table' ||
        s.element.name === 'mc:AlternateContent' ||
        s.element.name === 'p:contentPart' ||
        isLocked(s.element, 'noGrp'),
    )
  if (layoutBox !== undefined)
    return refuse('invalid', `"${layoutBox.name}" is a box of the layout and cannot join a group`)
  if (fixed !== undefined) return refuse('invalid', `"${fixed.name}" cannot join a group, as in PowerPoint`)
  const positions = shapes.map((s) => ownPosition(surround, s.element)),
    boxes = positions.flatMap((p) => (p === undefined ? [] : [outline(p)]))
  if (boxes.length !== shapes.length) return refuse('invalid', 'One of those shapes has no position')
  const chosen = new Set(shapes.map((s) => s.id)),
    inOrder = everyShape(surround.slide).filter((s) => chosen.has(s.id)),
    top = inOrder.at(-1),
    id = newShapeId(context)
  const made = newGroup(
    {
      id,
      number: numberFor(id, surround.slide),
      name: freeName(surround.slide, 'Group'),
      position: plain(around(boxes)),
    },
    [],
  )
  return [
    { kind: 'addShape', slide, group, after: top?.id, xml: keptXml(made) },
    ...inOrder.map((s, i): DeckChange => ({
      kind: 'moveShape',
      slide,
      shape: s.id,
      group: id,
      after: inOrder[i - 1]?.id,
    })),
    ...timingChange(slide, surround.slide, new Set(inOrder.map((s) => numberOfShape(s.element)))),
  ]
}
export function ungrouped(
  slide: SlideId,
  surround: Surroundings,
  view: ShapeView,
): readonly DeckChange[] | Refusal<'invalid' | 'not_allowed'> {
  if (view.element.name !== 'p:grpSp') return refuse('invalid', `"${view.name}" is not a group`)
  if (isLocked(view.element, 'noUngrp')) return refuse('not_allowed', `"${view.name}" is locked in this deck`)
  const outer = groupPosition(view.element),
    fill = elementsOf(child(view.element, 'p:grpSpPr') ?? view.element).find((e) => fillNames.includes(e.name)),
    list: DeckChange[] = []
  let last = view.id
  for (const inside of shapeElements(view.element)) {
    const id = idOfShape(inside),
      own = ownPosition(surround, inside)
    if (id === undefined) continue
    if (own !== undefined) {
      const moved = positioned(
          inside,
          outOfGroup(own, outer),
          inside.name === 'p:grpSp' ? groupPosition(inside).inner : undefined,
        ),
        transform = transformOf(moved)
      if (transform !== undefined) list.push(pieceChange(slide, id, 'position', transform))
    }
    const look = child(inside, 'p:spPr')
    if (look !== undefined && fill !== undefined && child(look, 'a:grpFill') !== undefined)
      list.push(
        pieceChange(
          slide,
          id,
          'look',
          withChildren(
            look,
            look.children
              .filter((c) => !isElement(c) || c.name !== 'a:xfrm')
              .map((c) => (isElement(c) && c.name === 'a:grpFill' ? fill : c)),
          ),
          child(inside, 'p:style'),
        ),
      )
    list.push({ kind: 'moveShape', slide, shape: id, group: view.seat.group, after: last })
    last = id
  }
  return [
    ...list,
    ...timingChange(slide, surround.slide, new Set([numberOfShape(view.element)])),
    { kind: 'removeShape', slide, shape: view.id },
  ]
}
