import * as Schema from 'effect/Schema'
import { giving, word } from './action.ts'

export const documentSection = giving({
  number: Schema.Int.check(Schema.isGreaterThan(0)),
  paper: giving({
    width: Schema.Finite.check(Schema.isGreaterThan(0)),
    height: Schema.Finite.check(Schema.isGreaterThan(0)),
  }),
  direction: word(['portrait', 'landscape']),
  margins: giving({
    top: Schema.Finite,
    bottom: Schema.Finite,
    left: Schema.Finite,
    right: Schema.Finite,
    header: Schema.Finite,
    footer: Schema.Finite,
  }),
  gutter: Schema.Finite,
  gutterSide: word(['left', 'right']),
  mirrored: Schema.Boolean,
  columns: Schema.Array(giving({ width: Schema.Finite.check(Schema.isGreaterThan(0)), after: Schema.Finite })).check(
    Schema.isMinLength(1),
  ),
  columnLine: Schema.Boolean,
  starts: word(['next page', 'same page', 'even page', 'odd page', 'next column']),
  pageNumbers: giving({ look: word(['1', 'i', 'I', 'a', 'A']), start: Schema.optional(Schema.Int) }),
  runningHeads: Schema.Array(
    giving({
      kind: word(['header', 'footer']),
      pages: word(['others', 'first', 'even']),
      text: Schema.String,
      inherited: Schema.Boolean,
    }),
  ),
}).annotate({
  description:
    'Page setup of a document section in points. An inherited header or footer comes from the section before',
})
export const wordCount = giving({
  words: Schema.Natural,
  characters: Schema.Natural,
  withoutSpaces: Schema.Natural,
})
