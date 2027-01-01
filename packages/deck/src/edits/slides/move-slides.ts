import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { DeckChange } from '../../model/changes.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { sectionAfter } from '../../model/sections.ts'
import { afterWhat, At, changes, slidesAt, Where } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const moveSlides = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'moveSlides',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Move slides in given order into the destination section.',
  input: taking({ slides: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(1_000)), where: Where }),
  resolve: (deck, input) => {
    const slides = slidesAt(deck, input.slides)
    if (isRefusal(slides)) return slides
    const after = afterWhat(deck, input.where, new Set(slides.map((s) => s.id)))
    if (isRefusal(after)) return after
    const section = sectionAfter(deck, after)
    let last = after
    const moves = slides.map((slide): DeckChange => {
      const change = { kind: 'moveSlide', slide: slide.id, after: last } as const
      last = slide.id
      return change
    })
    return changes(deck, [
      ...moves,
      ...(slides.every((s) => s.section === section)
        ? []
        : [
            {
              kind: 'setSections' as const,
              sections: deck.sections,
              slides: slides.map((s) => ({ slide: s.id, section })),
            },
          ]),
    ])
  },
  example: { slides: ['Slide 1'], where: 'end' },
})
