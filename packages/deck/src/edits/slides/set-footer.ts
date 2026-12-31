import { Schema } from 'effect'
import { taking, defineEdit, isRefusal } from '@office/core'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { footerChanges } from '../../model/footer-changes.ts'
import { At, changes } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'
export const setFooter = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'setFooter',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Toggle number, date and footer text.',
  input: taking({
    slides: Schema.optional(
      Schema.Array(At)
        .check(Schema.isMinLength(1), Schema.isMaxLength(1_000))
        .annotate({ description: 'Left out means every slide' }),
    ),
    number: Schema.optional(Schema.Boolean),
    date: Schema.optional(
      Schema.Union([Schema.Boolean, Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200))]).annotate({
        description: 'true for the date of the day, or a fixed text. false takes it away',
      }),
    ),
    text: Schema.optional(Schema.NullOr(Schema.String.check(Schema.isMaxLength(2_000)))),
  }),
  resolve: (deck, input, context) => {
    const edits = footerChanges(deck, input, context)
    return isRefusal(edits) ? edits : changes(deck, edits)
  },
  example: { number: true, text: 'Confidential' },
})
