import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { Deck, type DeckReader } from '../../model/deck.ts'
import { copiedSlide } from '../../model/slide-copy.ts'
import { afterWhat, At, changes, slideAt, Where } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const duplicateSlide = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'duplicateSlide', role: 'editor', refuses: ['deleted'],
  says: 'Copies a slide with its charts, pictures, notes and animations. Also from another deck, then without its notes: it takes the layout with the same name here, or brings its own',
  input: z.strictObject({ slide: At, position: Where.optional().describe('Left out means right after it, or at the end for a slide of another deck'), from: z.strictObject({ artifact: z.string().min(1), revision: z.int().min(0) }).optional() }),
  resolve: (deck, input, context) => {
    const opened = input.from === undefined ? deck : context.source?.(input.from.artifact, input.from.revision)
    if (input.from !== undefined && !(opened instanceof Deck)) return refuse('invalid', 'That version of the deck cannot be opened. Read that deck again, and send its revision')
    const source = opened instanceof Deck ? opened : deck, slide = slideAt(source, input.slide)
    if (isRefusal(slide)) return slide
    const after = input.position === undefined ? (source === deck ? slide.id : afterWhat(deck, 'end')) : afterWhat(deck, input.position)
    return isRefusal(after) ? after : changes(copiedSlide(deck, source, slide, after, context))
  },
  example: { slide: 'Slide 1' },
})
