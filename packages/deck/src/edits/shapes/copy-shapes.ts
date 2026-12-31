import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { otherDeck, taken } from '../../model/other-deck.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { carriedTableStyles } from '../../model/table-styles.ts'
import { copiedShapes } from '../../model/shape-copy.ts'
import { topOf } from '../../model/shape-tree.ts'
import { shapeOn } from '../../model/shapes.ts'
import { At, changes, shapesAt, slideAt, withStayed } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const step = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-100_000), Schema.isLessThanOrEqualTo(100_000))
export const copyShapes = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'copyShapes',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Copy shapes, pictures, tables or independent charts across slides or decks.',
  input: taking({
    shapes: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)),
    to: At.annotate({ description: 'A slide' }),
    moveX: Schema.optional(
      step.annotate({ description: 'Offset from first shape. Same slide defaults to 14 points.' }),
    ),
    moveY: Schema.optional(step),
    from: Schema.optional(
      taking({
        artifact: Schema.String.check(Schema.isMinLength(1)),
        revision: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)),
      }),
    ),
  }),
  resolve: (deck, input, context) => {
    const other = input.from === undefined ? undefined : otherDeck(input.from, context)
    if (isRefusal(other)) return other
    const named = shapesAt(other?.deck ?? deck, input.shapes),
      slide = slideAt(deck, input.to)
    if (isRefusal(named)) return named
    if (isRefusal(slide)) return slide
    const first = named[0].slide,
      took =
        other === undefined
          ? undefined
          : taken(
              other,
              first,
              named.map((s) => s.shape),
            ),
      source = took?.deck ?? deck,
      tree = source.tree(first.path)
    const shapes =
      source === (other?.deck ?? deck)
        ? named
        : named.flatMap((s) => {
            const shape = s.slide.id === first.id ? shapeOn(tree, s.shape.id) : s.shape
            return shape === undefined ? [] : [{ ...s, shape }]
          })
    if (shapes.length === 0)
      return refuse(
        'unsupported',
        'Those shapes are hidden, and some people who edit this deck may not edit that one. They stay there',
      )
    const from = surroundings(source, first.path),
      surround = surroundings(deck, slide.path)
    if (from === undefined || surround === undefined || shapes.some((s) => s.slide.id !== first.id))
      return refuse('invalid', 'Those shapes are on different slides. Copy them slide by slide')
    if (shapes.some((a) => shapes.some((b) => a.shape.groups.includes(b.shape.element))))
      return refuse('invalid', 'One of those shapes is inside another one')
    const same = source === deck && slide.id === first.id,
      sameLayout = source === deck && from.layoutPath === surround.layoutPath,
      shift = same ? 14 : 0
    const place = { slide, surround, moveX: input.moveX ?? shift, moveY: input.moveY ?? shift, keepBoxes: sameLayout }
    const styles =
      source === deck
        ? []
        : carriedTableStyles(
            deck,
            source,
            shapes.map((s) => s.shape.shown),
          )
    return withStayed(
      changes(deck, [
        ...styles,
        ...copiedShapes(
          deck,
          source,
          from,
          first,
          shapes.map((s) => s.shape),
          place,
          topOf(surround.slide),
          context,
          took?.artifact,
        ),
      ]),
      took?.stayed ?? [],
    )
  },
  example: { shapes: ['Slide 1/Title 1'], to: 'Slide 1', moveX: 20, moveY: 20 },
})
