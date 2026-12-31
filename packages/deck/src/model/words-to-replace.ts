import { Schema } from 'effect'
import { taking, byDefault } from '@office/core'
import { At } from './targets.ts'

export const WordsToReplace = taking({
  find: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
  replacement: Schema.String.check(Schema.isMaxLength(100_000)),
  in: Schema.optional(
    Schema.Array(At)
      .check(Schema.isMinLength(1), Schema.isMaxLength(500))
      .annotate({ description: 'Slides. Left out means the whole deck' }),
  ),
  matchCase: byDefault(Schema.Boolean, true),
  wholeWords: byDefault(Schema.Boolean, false),
  includeNotes: Schema.optional(Schema.Boolean),
  linksMayGo: Schema.optional(Schema.Boolean),
})
