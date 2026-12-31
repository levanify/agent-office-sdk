import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse, UserText } from '@office/core'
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
  says: 'Set slide numbers or deck start. Fetch Slide numbers for labels and fields.',
  input: taking({
    slides: Schema.optional(
      Schema.Array(At)
        .check(Schema.isMinLength(1), Schema.isMaxLength(1000))
        .annotate({ description: 'Leave out for all slides' }),
    ),
    format: Schema.optional(
      Schema.NullOr(Schema.String.check(Schema.isMinLength(3), Schema.isMaxLength(200))).annotate({
        description: 'Include {n} once for the slide number. null removes the number.',
      }),
    ),
    start: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000000)).annotate({
        description: 'Starting number of the entire presentation',
      }),
    ),
  }),
  resolve: (deck, { slides, format, start }, context) => {
    if (format === undefined && (slides !== undefined || start === undefined))
      return refuse('invalid', 'Give a format for the selected slides or set the first number for the presentation')
    if (typeof format === 'string' && (format.split('{n}').length !== 2 || /[\r\n\v]/.test(format)))
      return refuse('invalid', 'Include {n} exactly once in a single line')
    const list: DeckChange[] = []
    if (start !== undefined && String(start) !== deck.tree(deck.main)?.attributes['firstSlideNum'])
      list.push({ kind: 'firstSlideNumber', value: Schema.decodeUnknownSync(UserText)(String(start)) })
    if (format !== undefined) {
      const edits = footerChanges(deck, { slides, number: format === null ? false : { format } }, context, start)
      if (isRefusal(edits)) return edits
      list.push(...edits)
    }
    return list.length === 0 ? refuse('invalid', 'This is already the first number') : changes(deck, list)
  },
  example: { format: 'Page {n}', start: 5 },
})
