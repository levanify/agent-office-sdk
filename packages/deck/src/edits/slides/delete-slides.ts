import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { At, changes, slidesAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const deleteSlides = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'deleteSlides',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Delete slides, including the last.',
  input: z.strictObject({ slides: z.array(At).min(1).max(1_000) }),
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
