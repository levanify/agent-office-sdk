import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'
export const documentNote = giving({
  kind: word(['footnote', 'endnote']),
  placement: Schema.optional(word(['section', 'document'])),
  section: Schema.Int.check(Schema.isGreaterThan(0)),
  reference: Schema.String.check(Schema.isMinLength(1)),
  offset: Schema.Natural,
  format: Schema.String,
  start: Schema.Int.check(Schema.isGreaterThan(0)),
  restart: Schema.String,
  label: Schema.optional(Schema.String),
})
