import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import type { Element } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { drawingSeat, turnedBy, withoutOldCopy, withPlace, withSize, withTurn } from '../../model/drawing-place.ts'
import { Making } from '../../model/making.ts'
import { changedDrawing, drawingAt, withDescription } from '../../model/picture-tree.ts'
import { Wrap, withWrap } from '../../model/picture-wrap.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const point = Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-10_000), Schema.isLessThanOrEqualTo(10_000)),
  ),
  size = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_584)))
export const setPosition = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setPosition',
  refuses: ['deleted', 'changed_since', 'not_allowed', 'unsupported'],
  says: 'Sets the size, turn, place and description of pictures, charts and shapes. With only one size, they keep their proportions',
  input: taking({
    shapes: Schema.Array(At)
      .check(Schema.isMinLength(1), Schema.isMaxLength(100))
      .annotate({ description: 'Such as "picture 1"' }),
    width: size.annotate({ description: 'Points' }),
    height: size.annotate({ description: 'Points' }),
    rotation: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-3_600), Schema.isLessThanOrEqualTo(3_600)).annotate({
        description: 'Degrees, to the right',
      }),
    ),
    flipH: Schema.optional(Schema.Boolean),
    flipV: Schema.optional(Schema.Boolean),
    wrap: Schema.optional(Wrap),
    x: point.annotate({ description: 'Points from the left edge of the page. Only for a drawing that floats' }),
    y: point.annotate({ description: 'Points from the top edge of the page' }),
    moveX: point,
    moveY: point,
    description: Schema.optional(
      Schema.String.check(Schema.isMaxLength(2_000)).annotate({
        description: 'What it shows, for people who cannot see it',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    const { width, height, rotation, flipH, flipV, x, y, moveX, moveY, description, wrap } = input,
      resizes = width !== undefined || height !== undefined,
      turns = rotation !== undefined || flipH !== undefined || flipV !== undefined,
      moves = x !== undefined || y !== undefined || moveX !== undefined || moveY !== undefined,
      changed = new Map<string, Element>(),
      seen = new Set<Element>()
    if (wrap !== undefined && moves) return refuse('invalid', 'Change wrapping separately from the page offsets')
    if (!resizes && !turns && !moves && description === undefined && wrap === undefined)
      return refuse('invalid', 'Say what should change: a size, a turn, a place or a description')
    for (const address of input.shapes) {
      const at = drawingAt(doc, address)
      if (isRefusal(at)) return at
      if (seen.has(at.drawing)) return refuse('invalid', `${address} is named twice`)
      seen.add(at.drawing)
      const seat = drawingSeat(at.drawing)
      if (
        (resizes && seat.locked.size) ||
        ((moves || wrap !== undefined) && seat.locked.place) ||
        (turns && seat.locked.turn)
      )
        return refuse('not_allowed', `${address} is locked in the file`)
      if (turns && !seat.turns)
        return refuse('invalid', `${address} is a chart or a diagram, and those cannot be turned`)
      if (resizes && seat.canvas)
        return refuse('unsupported', `${address} is a drawing canvas. Its size cannot be changed here`)
      if (moves && !seat.floats)
        return refuse(
          'invalid',
          `${address} stands in the text like a letter. Move it with moveBlocks, or align its paragraph`,
        )
      if (wrap !== undefined && at.picture === undefined) return refuse('invalid', 'Text wrapping requires a picture')
      const { box } = at,
        ratio = box.width > 0 && box.height > 0 ? box.width / box.height : 1,
        next = {
          width: width ?? (height === undefined ? box.width : height * ratio),
          height: height ?? (width === undefined ? box.height : width / ratio),
        },
        turn = turnedBy(at.drawing, { rotation, flipH, flipV })
      const placed = moves ? withPlace(at.drawing, { x, y, moveX, moveY }) : at.drawing
      if (placed === undefined)
        return refuse(
          'invalid',
          `${address} is placed against a margin or by a share of the page. Say x and y instead of how far to move it`,
        )
      const wrapped = wrap === undefined ? placed : withWrap(placed, wrap)
      if (wrapped === undefined)
        return refuse('unsupported', 'The picture has placement extensions that cannot be converted safely')
      const sized = resizes ? withSize(wrapped, next, turn.rotation) : wrapped,
        turned = turns ? withTurn(sized, next, turn) : sized,
        done = description === undefined ? turned : withDescription(turned, description),
        before = changed.get(at.id) ?? at.element,
        after = changedDrawing(before, at.number, () => done)
      changed.set(at.id, resizes || turns || wrap !== undefined ? withoutOldCopy(after, at.number) : after)
    }
    return new Making(doc, context).steps(insteadOf(doc, [...changed.values()]))
  },
  example: { shapes: ['picture 1'], width: 120 },
})
