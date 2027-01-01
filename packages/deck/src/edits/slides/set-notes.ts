import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import { child } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { notesShape } from '../../model/note-paragraphs.ts'
import { notesChanges } from '../../model/notes.ts'
import { At, changes, slideAt } from '../../model/targets.ts'
import { emptyBody, plainText, replaceStretch, replaceWhole } from '../../model/text-body.ts'
import { stretchOf, TextPart } from '../../model/text-part.ts'
import { asChanges } from '../undo/put-back.ts'

export const setNotes = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setNotes',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Edit speaker notes, keeping unchanged formatting.',
  input: taking({ slide: At, text: Schema.String.check(Schema.isMaxLength(200_000)), part: Schema.optional(TextPart) }),
  resolve: (deck, { slide: address, text, part }, context) => {
    const slide = slideAt(deck, address)
    if (isRefusal(slide)) return slide
    const now =
        child(notesShape(deck.tree(deck.related(slide.path, 'notesSlide') ?? '')), 'p:txBody') ?? emptyBody('p:txBody'),
      stretch = part === undefined ? undefined : stretchOf(now, part)
    if (isRefusal(stretch)) return stretch
    return changes(
      deck,
      notesChanges(
        deck,
        slide.path,
        (body) =>
          stretch === undefined ? replaceWhole(body, plainText(text)) : replaceStretch(body, stretch, plainText(text)),
        context,
      ),
    )
  },
  example: { slide: 'Slide 1', text: 'Say what changed since last quarter' },
})
