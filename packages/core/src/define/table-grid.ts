import { cellAppearance } from './cell-appearance.ts'
import * as Schema from 'effect/Schema'
import { giving } from './action.ts'

const dimension = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0))
const id = Schema.String.check(Schema.isMinLength(1))
export const tableGrid = Schema.optional(
  giving({
    rows: Schema.Array(giving({ id, height: dimension })).annotate({
      description: 'Stable row IDs and saved heights in points',
    }),
    columns: Schema.Array(giving({ id, width: dimension })).annotate({
      description: 'Stable column IDs and saved widths in points',
    }),
    spans: Schema.Array(Schema.String.check(Schema.isPattern(/^[A-Z]+[1-9][0-9]*:[A-Z]+[1-9][0-9]*$/))).annotate({
      description: 'Merged rectangles in A1 notation',
    }),
  }),
)
export const tableCell = Schema.optional(
  giving({
    appearance: Schema.optional(cellAppearance),
    owner: Schema.String.check(Schema.isPattern(/^[A-Z]+[1-9][0-9]*$/)),
    covered: Schema.Boolean,
    rowSpan: Schema.Int.check(Schema.isGreaterThan(0)),
    columnSpan: Schema.Int.check(Schema.isGreaterThan(0)),
  }),
)
