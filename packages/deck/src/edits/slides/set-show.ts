import { taking, defineEdit, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { showChanges, visibleWithin } from '../../model/slide-show.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const number = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(10_000))
export const setShow = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setShow',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Repeat the slide show, or limit it to a range of slide numbers. null shows every slide',
  input: taking({
    loop: Schema.optional(Schema.Boolean),
    slides: Schema.optional(Schema.NullOr(taking({ from: number, to: number }))),
  }),
  resolve: (deck, { loop, slides }, context) => {
    if (loop === undefined && slides === undefined) return refuse('invalid', 'Say what should change: loop or slides')
    if (slides !== undefined && slides !== null) {
      if (slides.to < slides.from || slides.to > deck.slides.length)
        return refuse('invalid', `Choose a first and last slide number, in order, from 1 to ${deck.slides.length}`)
      if (visibleWithin(deck, slides).length === 0) return refuse('invalid', 'Every slide in that range is hidden')
    }
    return changes(deck, showChanges(deck, loop, slides, context))
  },
  example: { loop: true, slides: { from: 2, to: 4 } },
})
