import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { At, changes, slidesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const deleteSlides = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'deleteSlides',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Delete slides, including the last.',
  input: taking({ slides: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)) }),
  resolve: (deck, input) => {
    const slides = slidesAt(deck, input.slides)
    return isRefusal(slides)
      ? slides
      : changes(
          deck,
          slides.map((s) => ({ kind: 'removeSlide', slide: s.id })),
        )
  },
  example: { slides: ['Slide 1'] },
})
