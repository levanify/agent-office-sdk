import { z } from 'zod'
import { defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { footerChanges } from '../../model/footer-changes.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'
export const setFooter = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setFooter',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Shows or hides the slide number, the date and the footer text',
  input: z.strictObject({
    slides: z.array(At).min(1).max(1_000).optional().describe('Left out means every slide'),
    number: z.boolean().optional(),
    date: z
      .union([z.boolean(), z.string().min(1).max(200)])
      .optional()
      .describe('true for the date of the day, or a fixed text. false takes it away'),
    text: z.string().max(2_000).nullable().optional(),
  }),
  resolve: (deck, input, context) => {
    const edits = footerChanges(deck, input, context)
    return isRefusal(edits) ? edits : changes(deck, edits)
  },
  example: { number: true, text: 'Confidential' },
})
