import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { notesChanges } from '../../model/notes.ts'
import { At, changes, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setNotes = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'setNotes', role: 'editor', refuses: ['deleted'], says: 'Replaces the speaker notes of a slide',
  input: z.strictObject({ slide: At, text: z.string().max(200_000) }),
  resolve: (deck, input, context) => { const slide = slideAt(deck, input.slide); return isRefusal(slide) ? slide : changes(deck, notesChanges(deck, slide.path, input.text, context)) },
  example: { slide: 'Slide 1', text: 'Say what changed since last quarter' },
})
