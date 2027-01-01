import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, everyElement, isElement, withChildren } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { aboutShape } from '../../model/shape-tree.ts'
import { At, bodyChange, changes, textAt } from '../../model/targets.ts'
import { paragraphsOf } from '../../model/text-body.ts'
import { asChanges } from '../undo/put-back.ts'

export const moveParagraphs = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'moveParagraphs',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'Move styled paragraphs with links. See Text format of Slide 1/Title 1 for indices.',
  input: taking({
    at: At,
    paragraphs: Schema.Array(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)))
      .check(Schema.isMinLength(1), Schema.isMaxLength(1000))
      .annotate({ description: 'Consecutive paragraph numbers in the current text, starting at 1' }),
    to: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({
      description: 'Final number of the first moved paragraph, starting at 1',
    }),
  }),
  resolve: (deck, { at, paragraphs, to }) => {
    const place = textAt(deck, at)
    if (isRefusal(place)) return place
    if (place.found.mark !== undefined) return refuse('invalid', 'Name a shape or a table cell, not a linked number')
    const original = paragraphsOf(place.body)
    const sorted = paragraphs.toSorted((a, b) => a - b)
    const first = sorted[0] ?? 1
    if (sorted.some((n, i) => n !== first + i))
      return refuse('invalid', 'Choose consecutive paragraphs without repeats')
    const last = original.length - paragraphs.length + 1
    if (first > last || to > last)
      return refuse('invalid', 'That text contains ' + original.length + ' paragraphs. Keep the whole block inside it')
    if (first === to) return refuse('invalid', 'The selected paragraphs are already in that position')
    const timing = child(deck.tree(place.slide.path), 'p:timing')
    const number = aboutShape(place.shape.element)?.attributes['id']
    if (
      timing !== undefined &&
      everyElement(timing).some(
        (e) => e.name === 'p:spTgt' && e.attributes['spid'] === number && child(e, 'p:txEl') !== undefined,
      )
    )
      return refuse(
        'unsupported',
        'Moving text in this shape could change the paragraphs or letters targeted by its animation',
      )
    const ordered = [...original]
    const moved = ordered.splice(first - 1, paragraphs.length)
    ordered.splice(to - 1, 0, ...moved)
    let index = 0
    const body = withChildren(
      place.body,
      place.body.children.map((c) => (isElement(c) && c.name === 'a:p' ? (ordered[index++] ?? c) : c)),
    )
    return changes(deck, [bodyChange(place, body)])
  },
  example: { at: 'Slide 1/Content Placeholder 2', paragraphs: [2], to: 1 },
})
