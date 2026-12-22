import { z } from 'zod'
import { defineEdit, isRefusal, refuse, UserText } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import type { DeckChange } from '../../model/changes.ts'
import { footerChanges } from '../../model/footer-changes.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const setSlideNumbers = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setSlideNumbers',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'not_allowed', 'unsupported'],
  says: 'Set slide number fields on selected slides or change the first number for the whole presentation. Fetch Slide numbers to inspect each displayed label and its native field.',
  input: z.strictObject({
    slides: z.array(At).min(1).max(1000).optional().describe('Leave out for all slides'),
    format: z
      .string()
      .min(3)
      .max(200)
      .nullable()
      .optional()
      .describe('Include {n} once for the slide number. null removes the number.'),
    start: z.int().min(0).max(1000000).optional().describe('Starting number of the entire presentation'),
  }),
  resolve: (deck, { slides, format, start }, context) => {
    if (format === undefined && (slides !== undefined || start === undefined))
      return refuse('invalid', 'Give a format for the selected slides or set the first number for the presentation')
    if (typeof format === 'string' && (format.split('{n}').length !== 2 || /[\r\n\v]/.test(format)))
      return refuse('invalid', 'Include {n} exactly once in a single line')
    const list: DeckChange[] = []
    if (start !== undefined && String(start) !== deck.tree(deck.main)?.attributes['firstSlideNum'])
      list.push({ kind: 'firstSlideNumber', value: UserText.parse(String(start)) })
    if (format !== undefined) {
      const edits = footerChanges(deck, { slides, number: format === null ? false : { format } }, context, start)
      if (isRefusal(edits)) return edits
      list.push(...edits)
    }
    return list.length === 0 ? refuse('invalid', 'This is already the first number') : changes(deck, list)
  },
  example: { format: 'Page {n}', start: 5 },
})
