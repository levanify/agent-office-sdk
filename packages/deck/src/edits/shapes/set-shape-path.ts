import { defineEdit, isRefusal, refuse } from '@office/core'
import { child, elementsOf, withChild } from '@office/ooxml'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { timingChange } from '../../model/grouping.ts'
import { isLocked } from '../../model/locks.ts'
import { untiedFrom } from '../../model/moving.ts'
import { newPresetShape } from '../../model/new-shape.ts'
import { order } from '../../model/order.data.ts'
import { keptXml } from '../../model/parts.ts'
import { combined } from '../../model/path-boolean.ts'
import { contoursOf, twiceArea, type Contour, type Vertex } from '../../model/path-contours.ts'
import { ShapePathEdit } from '../../model/path-input.ts'
import { readPiece } from '../../model/pieces.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { extent, shapePath, withShapePath } from '../../model/shape-path.ts'
import { freeName, numberOfShape, shapeNumbers, topOf } from '../../model/shape-tree.ts'
import { changes, newShapeId, shapesAt, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

interface VertexChange {
  readonly operation: 'move' | 'insert' | 'remove'
  readonly contour: number
  readonly vertex: number
  readonly point?: Vertex
}
function revised(region: readonly Contour[], edit: VertexChange) {
  const contour = region[edit.contour]
  if (!contour || !contour.vertices[edit.vertex]) return undefined
  const ring = [...contour.vertices]
  if (edit.operation === 'remove') ring.splice(edit.vertex, 1)
  else if (edit.point !== undefined) {
    if (edit.operation === 'move') ring.splice(edit.vertex, 1, edit.point)
    else ring.splice(edit.vertex + 1, 0, edit.point)
  }
  if (twiceArea(ring) < 0 !== contour.hole) return undefined
  const contours = contoursOf(region.map((c) => (c === contour ? ring : c.vertices)))
  return contours?.every((c, i) => c.hole === region[i]?.hole) ? [contours] : undefined
}
export const setShapePath = defineEdit<DeckReader, Deck>()({
  ...asChanges,

  name: 'setShapePath',
  role: 'editor',
  refuses: ['deleted', 'invalid', 'unsupported', 'not_allowed'],
  says: 'Create a closed polygon using slide points. Merge straight-edged shapes by union, subtraction from the first, intersection, odd coverage or individual fragments. Move, insert after or remove a zero-based vertex on a contour.',
  input: ShapePathEdit,
  example: {
    operation: 'create',
    slide: 'Slide 1',
    name: 'Flag',
    vertices: [
      { x: 20, y: 20 },
      { x: 130, y: 60 },
      { x: 20, y: 100 },
    ],
  },
  resolve: (deck, input, context) => {
    if (input.operation === 'create') {
      const slide = slideAt(deck, input.slide)
      if (isRefusal(slide)) return slide
      const contours = contoursOf([input.vertices])
      if (!contours) return refuse('invalid', 'Give a simple polygon without repeated or crossing edges')
      const tree = deck.tree(slide.path),
        id = newShapeId(context)
      const shape = newPresetShape(
        {
          id,
          number: shapeNumbers(tree)(id),
          name: input.name ?? freeName(tree, 'Polygon'),
          position: extent(contours),
          description: undefined,
        },
        'rect',
      )
      return changes(deck, [
        { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(withShapePath(shape, contours)) },
      ])
    }
    const found = shapesAt(deck, 'operands' in input ? input.operands : [input.shape])
    if (isRefusal(found)) return found
    const [{ slide, shape: first }, ...rest] = found
    const tree = deck.tree(slide.path)
    if (!tree || rest.some((p) => p.slide.id !== slide.id))
      return refuse('invalid', 'Choose distinct shapes on the same slide')
    const numbers = new Set<string>()
    const regions: (readonly Contour[])[] = []
    for (const { shape } of found) {
      if (
        isLocked(shape.shown, 'noMove') ||
        isLocked(shape.shown, 'noResize') ||
        isLocked(shape.shown, 'noEditPoints') ||
        isLocked(shape.shown, 'noChangeShapeType')
      )
        return refuse('not_allowed', 'This shape is locked')
      const region = shapePath(shape)
      if (!region)
        return refuse('unsupported', 'Choose ungrouped, straight-edged shapes without text or layout placeholders')
      regions.push(region.contours)
      numbers.add(numberOfShape(shape.shown))
    }
    if (untiedFrom(slide.id, tree, numbers).length > 0) return refuse('unsupported', 'Disconnect attached lines first')
    const initial = regions[0]
    if (!initial) return refuse('invalid', 'Choose at least one shape')
    const result = 'operands' in input ? combined(regions, input.operation) : revised(initial, input)
    const [main, ...extra] = result ?? []
    if (!main)
      return refuse(
        'invalid',
        'Check vertex indices, intersections and winding. The result must be nonempty and fit the polygon limits.',
      )
    const removed = new Set(rest.map((p) => numberOfShape(p.shape.shown)))
    const revisedShape = withShapePath(first.element, main)
    const list: DeckChange[] = [
      ...timingChange(slide.id, tree, removed),
      ...rest.map(({ shape }) => ({ kind: 'removeShape' as const, slide: slide.id, shape: shape.id })),
      ...(['position', 'look'] as const).map((piece) =>
        pieceChange(slide.id, first.id, piece, ...elementsOf(readPiece(revisedShape, piece))),
      ),
    ]
    const reserve = shapeNumbers(tree)
    let after = first.id
    for (const [index, region] of extra.entries()) {
      const id = newShapeId(context)
      let shape = newPresetShape(
        {
          id,
          number: reserve(id),
          name: freeName(tree, 'Fragment', index),
          description: undefined,
          position: extent(region),
        },
        'rect',
      )
      for (const name of ['p:spPr', 'p:style']) {
        const value = child(first.shown, name)
        if (value) shape = withChild(shape, value, order.shape)
      }
      list.push({ kind: 'addShape', slide: slide.id, after, xml: keptXml(withShapePath(shape, region)) })
      after = id
    }
    return changes(deck, list)
  },
})
