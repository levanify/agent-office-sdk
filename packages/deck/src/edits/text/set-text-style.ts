import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { TextStyleInput, withTextStyle } from '../../model/style-input.ts'
import { At, bodyChange, changes, textAt } from '../../model/targets.ts'
import { changeRuns } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { asChanges } from '../undo/put-back.ts'

export const setTextStyle = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setTextStyle',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Style all or part of shape or cell text.',
  input: taking({ at: At, part: Schema.optional(TextPart), style: TextStyleInput }),
  resolve: (deck, input) => {
    const place = textAt(deck, input.at)
    if (isRefusal(place)) return place
    const stretch = stretchOf(place.body, input.part, place.found.mark)
    return isRefusal(stretch)
      ? stretch
      : changes(deck, [
          bodyChange(
            place,
            changeRuns(place.body, stretch, (settings) => withTextStyle(settings, input.style)),
          ),
        ])
  },
  example: { at: 'Slide 1/Title 1', style: { bold: true, colour: { theme: 'accent1' } } },
})
