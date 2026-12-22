import { defineEdit, isRefusal, refuse } from '@office/core'
import type { Element } from '@office/ooxml'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { drawingSeat, turnedBy, withoutOldCopy, withPlace, withSize, withTurn } from '../../model/drawing-place.ts'
import { Making } from '../../model/making.ts'
import { changedDrawing, drawingAt, withDescription } from '../../model/picture-tree.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const point = z.number().min(-10_000).max(10_000).optional(),
  size = z.number().min(1).max(1_584).optional()
export const setPosition = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setPosition',
  refuses: ['deleted', 'changed_since', 'not_allowed', 'unsupported'],
  says: 'Sets the size, the turn, the place and the description of pictures, charts and shapes. They keep their proportions when only one size is given',
  input: z.strictObject({
    shapes: z.array(At).min(1).max(100).describe('Such as "picture 1"'),
    width: size.describe('Points'),
    height: size.describe('Points'),
    rotation: z.number().min(-3_600).max(3_600).optional().describe('Degrees, to the right'),
    flipH: z.boolean().optional(),
    flipV: z.boolean().optional(),
    x: point.describe('Points from the left edge of the page. Only for a drawing that floats'),
    y: point.describe('Points from the top edge of the page'),
    moveX: point,
    moveY: point,
    description: z.string().max(2_000).optional().describe('What it shows, for people who cannot see it'),
  }),
  resolve: (doc, input, context) => {
    const { width, height, rotation, flipH, flipV, x, y, moveX, moveY, description } = input,
      resizes = width !== undefined || height !== undefined,
      turns = rotation !== undefined || flipH !== undefined || flipV !== undefined,
      moves = x !== undefined || y !== undefined || moveX !== undefined || moveY !== undefined,
      changed = new Map<string, Element>(),
      seen = new Set<Element>()
    if (!resizes && !turns && !moves && description === undefined)
      return refuse('invalid', 'Say what should change: a size, a turn, a place or a description')
    for (const address of input.shapes) {
      const at = drawingAt(doc, address)
      if (isRefusal(at)) return at
      if (seen.has(at.drawing)) return refuse('invalid', `${address} is named twice`)
      seen.add(at.drawing)
      const seat = drawingSeat(at.drawing)
      if ((resizes && seat.locked.size) || (moves && seat.locked.place) || (turns && seat.locked.turn))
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
      const sized = resizes ? withSize(placed, next, turn.rotation) : placed,
        turned = turns ? withTurn(sized, next, turn) : sized,
        done = description === undefined ? turned : withDescription(turned, description),
        before = changed.get(at.id) ?? at.element,
        after = changedDrawing(before, at.number, () => done)
      changed.set(at.id, resizes || turns ? withoutOldCopy(after, at.number) : after)
    }
    return new Making(doc, context).steps(insteadOf(doc, [...changed.values()]))
  },
  example: { shapes: ['picture 1'], width: 120 },
})
