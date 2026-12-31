import { Schema } from 'effect'
import { Amount, UserText, listOf, record } from '@office/core'
import { Area } from './cell.ts'
import { ColumnKey, DrawingId, RowKey, SheetId, TableId } from './ids.ts'

export const aggregations = ['sum', 'count', 'average', 'min', 'max', 'countNumbers'] as const
export const timelineUnits = ['day', 'month', 'quarter', 'year'] as const
export type TimelineUnit = (typeof timelineUnits)[number]
export const dateGroups = ['none', 'month', 'quarter', 'year', 'monthOfYear'] as const
export const pivotOrders = ['label', 'largest', 'smallest'] as const
export const pivotDisplays = ['value', 'runningTotal', 'shareOfRow', 'shareOfColumn', 'shareOfTotal', 'rank'] as const
const selection = record({
  column: ColumnKey,
  members: listOf(Schema.Union([Amount, UserText, Schema.Boolean, Schema.Null])),
})
export const pivotLayouts = ['tabular', 'compact'] as const
const PivotValue = record({
  column: ColumnKey,
  aggregate: Schema.Literals(aggregations),
  name: Schema.optional(UserText),
})
export type PivotValue = typeof PivotValue.Type
export const pivotGrouping = {
  showAs: Schema.optional(Schema.Literals(pivotDisplays)),
  rowDates: Schema.optional(Schema.Literals(dateGroups)),
  columnDates: Schema.optional(Schema.Literals(dateGroups)),
  rowOrder: Schema.optional(Schema.Literals(pivotOrders)),
} as const
const operand = Schema.Union([
  record({ column: ColumnKey }),
  record({ value: Amount }),
  Schema.Literals(['+', '-', '*', '/']),
])
export const pivotScopes = ['row', 'group'] as const
export const PivotExpression = record({ name: UserText, scope: Schema.Literals(pivotScopes), program: listOf(operand) })
export type PivotExpression = typeof PivotExpression.Type
export const Pivot = record({
  sourceArea: Schema.optional(Area),
  chart: Schema.optional(DrawingId),
  expression: Schema.optional(PivotExpression),
  ...pivotGrouping,
  filtersFrom: Schema.optional(record({ sheet: SheetId, row: RowKey, column: ColumnKey })),
  filter: Schema.optional(selection),
  dateWindow: Schema.optional(
    record({
      column: ColumnKey,
      from: UserText,
      through: UserText,
      granularity: Schema.optional(Schema.Literals(timelineUnits)),
    }),
  ),
  area: Area,
  source: SheetId,
  table: TableId,
  rows: ColumnKey,
  moreRows: Schema.optional(listOf(ColumnKey)),
  columns: Schema.optional(ColumnKey),
  values: ColumnKey,
  aggregate: Schema.Literals(aggregations),
  valueName: Schema.optional(UserText),
  moreValues: Schema.optional(listOf(PivotValue)),
  layout: Schema.optional(Schema.Literals(pivotLayouts)),
})
export type Pivot = typeof Pivot.Type
