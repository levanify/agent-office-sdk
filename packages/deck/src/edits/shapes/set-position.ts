import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import type { ShapeId } from '../../model/ids.ts'
import { surroundings } from '../../model/inherit.ts'
import { isLocked } from '../../model/locks.ts'
import { ConnectorPorts, connectLine } from '../../model/connector-ports.ts'
import { changeShape } from '../../model/shape-tree.ts'
import { movedShapes, ownPosition, positionChanges } from '../../model/moving.ts'
import { onSlide, type ShapePosition } from '../../model/position.ts'
import { resizedTable } from '../../model/table-size.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { tableIn } from '../../model/table-ids.ts'
import { At, changes, shapesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const point = Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100_000), Schema.isLessThanOrEqualTo(100_000)),
  ),
  size = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(100_000)))
export const setPosition = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setPosition',
  role: 'editor',
  refuses: ['deleted', 'not_allowed', 'unsupported'],
  says: 'Transform shapes and lines. Reconnect via connectorPorts alone. One size preserves image ratio.',
  input: taking({
    connectorPorts: Schema.optional(ConnectorPorts),
    shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)),
    x: point,
    y: point,
    moveX: point,
    moveY: point,
    width: size,
    height: size,
    rotation: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-3600), Schema.isLessThanOrEqualTo(3600)),
    ),
    flipH: Schema.optional(Schema.Boolean),
    flipV: Schema.optional(Schema.Boolean),
  }),
  resolve: (deck, input) => {
    const shapes = shapesAt(deck, input.shapes)
    if (isRefusal(shapes)) return shapes
    if (input.connectorPorts !== undefined) {
      if (shapes.length !== 1 || Object.keys(input).some((key) => key !== 'shapes' && key !== 'connectorPorts'))
        return refuse('invalid', 'Connect one line separately from moving it')
      const { shape, slide } = shapes[0]
      if (shape.kind !== 'line') return refuse('invalid', 'Choose a line to connect')
      if (isLocked(shape.element, 'noMove') || isLocked(shape.element, 'noResize'))
        return refuse('not_allowed', 'This line is locked in this deck')
      const around = surroundings(deck, slide.path)
      const own = around === undefined ? undefined : ownPosition(around, shape.element)
      if (own === undefined || around === undefined) return refuse('invalid', 'This line has no position')
      const line = connectLine(
        deck,
        slide,
        shape.element,
        onSlide(own, shape.groups),
        shape.groups,
        input.connectorPorts,
      )
      if (isRefusal(line)) return line
      const next = changeShape(around.slide, shape.id, () => line)
      return changes(deck, positionChanges(slide.id, around.slide, next))
    }
    const bySlide = new Map<(typeof shapes)[number]['slide'], Map<ShapeId, ShapePosition>>(),
      tables: DeckChange[] = []
    for (const { slide, shape } of shapes) {
      const around = surroundings(deck, slide.path),
        own = around === undefined ? undefined : ownPosition(around, shape.element)
      if (
        shape.kind === 'kept' &&
        (shape.element.name === 'mc:AlternateContent' || shape.element.name === 'p:contentPart')
      )
        return refuse('unsupported', `"${shape.name}" is kept as it is and cannot be moved`)
      if (own === undefined)
        return refuse('invalid', `"${shape.name}" has no position of its own, and its layout gives none`)
      const resizes = input.width !== undefined || input.height !== undefined,
        moves = input.x !== undefined || input.y !== undefined || input.moveX !== undefined || input.moveY !== undefined
      if (
        (moves && isLocked(shape.element, 'noMove')) ||
        (resizes && isLocked(shape.element, 'noResize')) ||
        (input.rotation !== undefined && isLocked(shape.element, 'noRot'))
      )
        return refuse('not_allowed', `"${shape.name}" is locked in this deck`)
      const turnable = shape.kind !== 'table' && shape.kind !== 'chart'
      if (!turnable && (input.rotation !== undefined || input.flipH !== undefined || input.flipV !== undefined))
        return refuse('invalid', `A ${shape.kind} cannot be turned or flipped`)
      const now = onSlide(own, shape.groups),
        keeps = isLocked(shape.element, 'noChangeAspect') && now.width > 0 && now.height > 0
      const width =
          input.width ?? (keeps && input.height !== undefined ? (now.width * input.height) / now.height : now.width),
        height =
          input.height ?? (keeps && input.width !== undefined ? (now.height * input.width) / now.width : now.height)
      const next = {
        x: (input.x ?? now.x) + (input.moveX ?? 0),
        y: (input.y ?? now.y) + (input.moveY ?? 0),
        width,
        height,
        rotation: input.rotation ?? now.rotation,
        flipH: input.flipH ?? now.flipH,
        flipV: input.flipV ?? now.flipV,
      }
      bySlide.set(slide, (bySlide.get(slide) ?? new Map<ShapeId, ShapePosition>()).set(shape.id, next))
      const table = tableIn(shape.element)
      if (table !== undefined && resizes)
        tables.push(
          pieceChange(
            slide.id,
            shape.id,
            'table',
            resizedTable(table, now.width === 0 ? 1 : width / now.width, now.height === 0 ? 1 : height / now.height),
          ),
        )
    }
    const moved = [...bySlide].flatMap(([slide, next]) => {
      const around = surroundings(deck, slide.path)
      return around === undefined ? [] : movedShapes(slide.id, around, next)
    })
    return changes(deck, [...moved, ...tables])
  },
  example: { shapes: ['Slide 1/Title 1'], x: 60, y: 40, width: 600 },
})
