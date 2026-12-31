import { Schema } from 'effect'
import { giving, taking, word } from './action.ts'

const predicates = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'] as const
const filterColour = Schema.optional(Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)))
const condition = taking({
  is: Schema.Literals(predicates),
  value: Schema.Union([Schema.String, Schema.Finite]).annotate({
    description: 'In text, * stands for any letters and ? for one',
  }),
})
export const FilterAsk = taking({
  fill: filterColour,
  font: filterColour,
  column: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)).annotate({
    description: 'The heading of the column, or its letter',
  }),
  values: Schema.optional(
    Schema.Array(Schema.Union([Schema.String, Schema.Finite]))
      .check(Schema.isMaxLength(10_000))
      .annotate({ description: 'Show only these, as the cells show them' }),
  ),
  blanks: Schema.optional(Schema.Boolean.annotate({ description: 'Show empty cells too' })),
  conditions: Schema.optional(Schema.Array(condition).check(Schema.isMinLength(1), Schema.isMaxLength(2))),
  both: Schema.optional(Schema.Boolean.annotate({ description: 'true when both conditions must hold' })),
  top: Schema.optional(
    Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(500)).annotate({
      description: 'Show only the largest numbers, such as 10',
    }),
  ),
})
export type FilterAsk = typeof FilterAsk.Type
export const filterView = taking({
  name: Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(80)),
  columns: Schema.Array(FilterAsk).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
})
export type FilterView = typeof filterView.Type
export const shownFilter = giving({
  ...filterView.fields,
  columns: Schema.Array(
    giving({
      ...FilterAsk.fields,
      conditions: Schema.optional(
        Schema.Array(giving({ ...condition.fields, is: word(predicates) })).check(
          Schema.isMinLength(1),
          Schema.isMaxLength(2),
        ),
      ),
    }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
})
export const duplicateKeys = taking({
  keys: Schema.Array(Schema.String.check(Schema.isPattern(/^[a-zA-Z]{1,3}$/))).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(64),
  ),
  keep: Schema.optional(Schema.Literals(['first', 'last'])),
  headings: Schema.optional(Schema.Boolean),
  matchCase: Schema.optional(Schema.Boolean),
})
export type DuplicateKeys = typeof duplicateKeys.Type
export const splitFields = taking({
  delimiter: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(32)),
  quote: Schema.optional(Schema.String.check(Schema.isMaxLength(1))),
  destination: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(500))),
})
export type SplitFields = typeof splitFields.Type
export const cellFind = taking({
  text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
  inside: Schema.Literals(['value', 'shown', 'formula']),
  matchCase: Schema.optional(Schema.Boolean),
  wholeCell: Schema.optional(Schema.Boolean),
})
export type CellFind = typeof cellFind.Type
