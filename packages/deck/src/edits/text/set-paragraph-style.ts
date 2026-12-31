import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { withAttributes } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toUnits } from '../../model/ids.ts'
import { ParagraphStyleInput, withParagraphStyle } from '../../model/style-input.ts'
import { At, bodyChange, changes, textAt } from '../../model/targets.ts'
import { changeParagraphs } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { placeholderOf } from '../../model/shapes.ts'
import { asChanges } from '../undo/put-back.ts'

export const setParagraphStyle = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setParagraphStyle',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Set alignment, spacing, bullets and outline level.',
  input: taking({
    at: At,
    part: Schema.optional(TextPart),
    style: ParagraphStyleInput,
    named: Schema.optional(Schema.String).annotate({ description: 'Only documents have named styles' }),
  }),
  resolve: (deck, input) => {
    if (input.named !== undefined)
      return refuse('unsupported', 'A deck has no named styles. Choose a layout, or a level')
    const place = textAt(deck, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.body, input.part, place.found.mark),
      { style } = input
    if (isRefusal(stretch)) return stretch
    const marked =
      style.bullet !== undefined &&
      style.bullet !== null &&
      style.bullet !== 'none' &&
      placeholderOf(place.shape.element) === undefined
    return changes(deck, [
      bodyChange(
        place,
        changeParagraphs(place.body, stretch, (settings) => {
          const next = withParagraphStyle(settings, style),
            level = Number(next.attributes['lvl'] ?? 0) + 1
          return marked && next.attributes['marL'] === undefined && next.attributes['indent'] === undefined
            ? withAttributes(next, { marL: toUnits(18 * level), indent: toUnits(-18) })
            : next
        }),
      ),
    ])
  },
  example: { at: 'Slide 1/Title 1', style: { align: 'centre', spaceAfter: 6 } },
})
