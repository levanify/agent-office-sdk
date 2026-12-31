import { Schema } from 'effect'
import { taking } from '@office/core'
import { aggregations, pivotGrouping, pivotLayouts, pivotScopes } from '../model/sheet-parts.ts'
import { CellAddress } from './inputs.ts'
import { windowOfDates } from './pivot-window.ts'

const calculation = taking({
  name: Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
  scope: Schema.Literals(pivotScopes).annotate({
    description: 'row calculates before aggregation. group aggregates each field before calculating each subtotal',
  }),
  formula: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4096)).annotate({
    description: 'Arithmetic over source columns, for example ([Sales]-[Cost])/[Sales]',
  }),
})
const heading = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
  field = Schema.optional(heading)
const valueField = taking({
  field: heading,
  aggregate: Schema.optional(Schema.Literals(aggregations)),
  name: Schema.optional(Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(255))),
})
const selection = Schema.optional(
  Schema.NullOr(
    taking({
      field: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
      members: Schema.Array(
        Schema.Union([Schema.String.check(Schema.isMaxLength(32767)), Schema.Finite, Schema.Boolean, Schema.Null]),
      ).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
    }),
  ),
)
export const PivotInput = taking({
  ...pivotGrouping,
  chart: Schema.optional(
    Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000))).annotate({
      description: 'Bind an existing chart by name or ID to the pivot body. Set null to detach it',
    }),
  ),
  expression: Schema.optional(Schema.NullOr(calculation)),
  filtersFrom: Schema.optional(Schema.NullOr(CellAddress)),
  dateWindow: Schema.optional(Schema.NullOr(windowOfDates)),
  filter: selection,
  at: CellAddress,
  moveTo: Schema.optional(CellAddress),
  source: field,
  rows: Schema.optional(
    Schema.Union([heading, Schema.Array(heading).check(Schema.isMinLength(1), Schema.isMaxLength(5))]),
  ),
  columns: Schema.optional(Schema.NullOr(heading).annotate({ description: 'null: none' })),
  values: Schema.optional(
    Schema.Union([
      heading,
      valueField,
      Schema.Array(Schema.Union([heading, valueField])).check(Schema.isMinLength(1), Schema.isMaxLength(12)),
    ]).annotate({ description: 'One or several fields' }),
  ),
  layout: Schema.optional(
    Schema.NullOr(Schema.Literals(pivotLayouts)).annotate({ description: 'compact puts all row fields in one column' }),
  ),
  aggregate: Schema.optional(Schema.Literals(aggregations)),
  remove: Schema.optional(Schema.Boolean),
})
