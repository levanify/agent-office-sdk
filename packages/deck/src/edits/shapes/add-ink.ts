import { taking, defineEdit, refuse } from '@office/core'
import { Schema } from 'effect'
import { findPlace } from '../../model/address.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { keptXml } from '../../model/parts.ts'
import { ShapeName } from '../../model/place-input.ts'
import { freeName, numberFor, topOf } from '../../model/shape-tree.ts'
import { inkShape, maxInkPoints, maxInkStrokes } from '../../model/slide-ink.ts'
import { At, changes, newShapeId } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'
const coordinate = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
export const addInk = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'addInk',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Save ink (0–1, 4096 points total)',
  input: taking({
    slide: At,
    strokes: Schema.Array(
      Schema.Array(taking({ x: coordinate, y: coordinate })).check(
        Schema.isMinLength(2),
        Schema.isMaxLength(maxInkPoints),
      ),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(maxInkStrokes)),
    name: Schema.optional(ShapeName),
  }),
  resolve: (deck, input, context) => {
    const at = findPlace(deck, input.slide)
    if (at === undefined || at.shape !== undefined || at.notes === true)
      return refuse('invalid', 'Choose a slide for the ink')
    const { slide } = at,
      tree = deck.tree(slide.path),
      id = newShapeId(context)
    const shape = inkShape(deck, id, numberFor(id, tree), input.name ?? freeName(tree, 'Ink'), input.strokes)
    if (shape === undefined)
      return refuse('invalid', 'Use at most 4096 points total and at least two distinct positions per stroke')
    return changes(deck, [{ kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(shape) }])
  },
  example: {
    slide: 'Slide 1',
    strokes: [
      [
        { x: 0, y: 0 },
        { x: 1, y: 1 },
      ],
    ],
  },
})
