import { z } from 'zod'
import { defineEdit, refuse, UserText } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const rename = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'rename', role: 'editor', says: 'Gives the deck another title', refuses: ['deleted'],
  input: z.strictObject({ title: z.string().max(500) }),
  resolve: (deck, { title }) => (title.trim() === '' ? refuse('invalid', 'A title cannot be empty') : changes(deck, [{ kind: 'title', title: UserText.parse(title.trim()) }])),
  example: { title: 'Board update' },
})
