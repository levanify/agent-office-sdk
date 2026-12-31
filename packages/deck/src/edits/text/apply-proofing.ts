import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { isInsideSign, proofLanguages } from '@office/draw'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { editableWords, textMark } from '../../model/proofing.ts'
import { At, bodyChange, changes, textAt } from '../../model/targets.ts'
import { bodyText, replaceStretch } from '../../model/text-body.ts'
import { asChanges } from '../undo/put-back.ts'

export const applyProofing = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'applyProofing',
  role: 'editor',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed'],
  says: 'Apply selected corrections to one shape or cell. Fetch Proofing en-US of Slide 1 for offsets and was.',
  input: taking({
    at: At,
    language: Schema.Literals(proofLanguages),
    was: Schema.String.check(Schema.isPattern(/^[a-f0-9]{32}$/)),
    fixes: Schema.Array(
      taking({
        from: Schema.Natural,
        to: Schema.Int.check(Schema.isGreaterThan(0)),
        replacement: Schema.String.check(Schema.isMaxLength(2000)),
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(100)),
  }),
  resolve: (deck, { at, was, fixes }) => {
    const where = textAt(deck, at)
    if (isRefusal(where)) return where
    if (where.found.mark !== undefined) return refuse('invalid', 'Choose a shape or a table cell')
    const text = bodyText(where.body)
    if (textMark(text) !== was) return refuse('changed_since', 'Check the current text again')
    const spans = editableWords(where.body)
    const ordered = fixes.toSorted((a, b) => b.from - a.from)
    let edge = text.length
    for (const { from, to, replacement } of ordered) {
      if (
        from >= to ||
        to > edge ||
        isInsideSign(text, from) ||
        isInsideSign(text, to) ||
        !spans.some((span) => from >= span.from && to <= span.to)
      )
        return refuse('invalid', 'Choose distinct complete characters in editable English words')
      if (
        !replacement.isWellFormed() ||
        /[\p{Cc}\uFFFC\uFFFE\uFFFF]/u.test(replacement) ||
        text.slice(from, to) === replacement
      )
        return refuse('invalid', 'Use a different plain text replacement')
      edge = from
    }
    const next = ordered.reduce((body, fix) => replaceStretch(body, fix, fix.replacement), where.body)
    return changes(deck, [bodyChange(where, next)])
  },
  example: {
    at: 'Slide 1/Content Placeholder 2',
    language: 'en-US',
    was: '6b813ed750fc76851668efaec5df7c0c',
    fixes: [{ from: 0, to: 5, replacement: 'Opening' }],
  },
})
