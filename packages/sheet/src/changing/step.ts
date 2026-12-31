import { RangePolicy } from '../model/range-policy.ts'
import { Schema } from 'effect'
import { oneBy, Amount, KeptXml, UserText, lastingText, type LastingTextSchema, listOf, record } from '@office/core'
import { Comment, Link, Source } from '@office/draw'
import { Area, Result, RichText, Scalar, StoredFormula, Typed } from '../model/cell.ts'
import { runsOf } from '../model/axis.ts'
import { ColumnKey, Index, RowKey, SheetId } from '../model/ids.ts'
import {
  CellLink,
  Drawing,
  Filter,
  FormatRule,
  InputRule,
  Note,
  Scenario,
  Page,
  Protection,
  SheetParts,
  Sparkline,
  Table,
  View,
} from '../model/sheet-parts.ts'
import { Pivot } from '../model/pivot-parts.ts'
import { CellStyle } from '../model/style.ts'
import { wentFields } from './went.ts'
import { Calculation, Structure, DefinedName, OutsideBook, visibilities } from '../model/workbook.ts'

export const Content = record({
  typed: Schema.optional(Typed),
  rich: Schema.optional(RichText),
  formula: Schema.optional(StoredFormula),
  result: Schema.optional(Result),
  spilledFrom: Schema.optional(record({ row: RowKey, column: ColumnKey })),
})
export type Content = typeof Content.Type
export const CellWas = record({
  row: RowKey,
  column: ColumnKey,
  content: Schema.optional(Content),
  style: Schema.optional(Index),
  absent: Schema.optional(Schema.Literals(['content', 'style', 'both'])),
})
export type CellWas = typeof CellWas.Type
export const StyledCells = record({ styles: listOf(CellStyle), cells: listOf(CellWas) })
export const SizeWas = record({
  size: Schema.optional(Amount),
  measured: Schema.optional(Schema.Literal(true)),
  hidden: Schema.Boolean,
  filtered: Schema.optional(Schema.Boolean),
  manuallyHidden: Schema.optional(Schema.Literal(true)),
  closedLevels: Schema.optional(Amount),
  level: Amount,
  folded: Schema.Boolean,
  look: Schema.optional(CellStyle),
})
export type SizeWas = typeof SizeWas.Type

const swapOf = <T extends Schema.Codec<unknown, unknown>>(item: T) =>
  record({ from: Schema.optional(item), to: Schema.optional(item), at: Schema.optional(Amount) })
const items = <const Name extends string, T extends Schema.Codec<unknown, unknown>>(name: Name, item: T) =>
  record({ do: Schema.Literal(name), sheet: SheetId, items: listOf(swapOf(item)) })
const one = <const Name extends string, T extends Schema.Codec<unknown, unknown>>(name: Name, item: T) =>
  record({ do: Schema.Literal(name), sheet: SheetId, from: item, to: item })
const Standard = record({ standardWidth: Amount, standardHeight: Amount })
const Self = record({ name: UserText, visibility: Schema.Literals(visibilities) })
export const SheetWhole = Schema.suspend(() =>
  record({
    id: SheetId,
    name: UserText,
    visibility: Schema.Literals(visibilities),
    part: Schema.optional(UserText),
    parts: SheetParts,
    rows: runsOf(RowKey),
    columns: runsOf(ColumnKey),
    rowSizes: listOf(record({ row: RowKey, size: SizeWas })),
    columnSizes: listOf(record({ column: ColumnKey, size: SizeWas })),
    content: StyledCells,
  }),
)
export type SheetWhole = typeof SheetWhole.Type

export const PictureBytes: LastingTextSchema<'PictureBytes'> = lastingText('PictureBytes', 70_000_000)
export const Step = Schema.suspend(() =>
  oneBy('do', [
    record({ do: Schema.Literal('cells'), sheet: SheetId, styles: listOf(CellStyle), cells: listOf(CellWas) }),
    record({ do: Schema.Literal('rowsIn'), sheet: SheetId, before: RowKey, rows: runsOf(RowKey) }),
    record({
      do: Schema.Literal('rowsOut'),
      sheet: SheetId,
      rows: runsOf(RowKey),
      fill: runsOf(RowKey),
      forget: Schema.Boolean,
    }),
    record({ do: Schema.Literal('columnsIn'), sheet: SheetId, before: ColumnKey, columns: runsOf(ColumnKey) }),
    record({
      do: Schema.Literal('columnsOut'),
      sheet: SheetId,
      columns: runsOf(ColumnKey),
      fill: runsOf(ColumnKey),
      forget: Schema.Boolean,
    }),
    record({
      do: Schema.Literal('rowSizes'),
      sheet: SheetId,
      items: listOf(record({ row: RowKey, from: Schema.optional(SizeWas), to: Schema.optional(SizeWas) })),
    }),
    record({
      do: Schema.Literal('columnSizes'),
      sheet: SheetId,
      items: listOf(record({ column: ColumnKey, from: Schema.optional(SizeWas), to: Schema.optional(SizeWas) })),
    }),
    items('merges', Area),
    items('links', CellLink),
    items('inputRules', InputRule),
    items('formatRules', FormatRule),
    items('tables', Table),
    items('scenarios', Scenario),
    items('pivots', Pivot),
    items('notes', Note),
    items('drawings', Drawing),
    items('sparklines', Sparkline),
    one('filter', Schema.NullOr(Filter)),
    one('view', View),
    one('page', Page),
    one('rangePolicies', listOf(RangePolicy)),
    one('protection', Schema.NullOr(Protection)),
    one('standard', Standard),
    one('self', Self),
    record({
      do: Schema.Literal('sheetIn'),
      copied: Schema.optional(Schema.Literal(true)),
      sheet: SheetWhole,
      after: Schema.NullOr(SheetId),
    }),
    record({ do: Schema.Literal('sheetOut'), copied: Schema.optional(Schema.Literal(true)), sheet: SheetId }),
    record({ do: Schema.Literal('sheetMoved'), sheet: SheetId, after: Schema.NullOr(SheetId) }),
    record({ do: Schema.Literal('names'), items: listOf(swapOf(DefinedName)) }),
    record({ do: Schema.Literal('structure'), from: Schema.NullOr(Structure), to: Schema.NullOr(Structure) }),
    record({ do: Schema.Literal('calculation'), from: Calculation, to: Calculation }),
    record({ do: Schema.Literal('outside'), items: listOf(swapOf(OutsideBook)) }),
    record({ do: Schema.Literal('title'), from: UserText, to: UserText }),
    record({ do: Schema.Literal('comments'), items: listOf(swapOf(Comment)) }),
    record({ do: Schema.Literal('citedLinks'), items: listOf(swapOf(Link)) }),
    record({
      do: Schema.Literal('results'),
      sheet: SheetId,
      cells: listOf(
        record({ row: RowKey, column: ColumnKey, value: Schema.optional(Scalar), reads: Schema.optional(UserText) }),
      ),
    }),
    record({ do: Schema.Literal('picture'), path: UserText, to: Schema.optional(PictureBytes) }),
    record({
      do: Schema.Literal('kept'),
      path: UserText,
      from: Schema.optional(KeptXml),
      to: Schema.optional(KeptXml),
    }),
    record({ do: Schema.Literal('sources'), items: listOf(swapOf(Source)) }),
    record({ do: Schema.Literal('went'), ...wentFields() }),
  ]),
)
export type Step = typeof Step.Type
export const Steps = record({ steps: listOf(Step), origin: Schema.optional(Schema.Literal('setHyperlink')) })
export type Steps = typeof Steps.Type
export type Swap<T> = { readonly from?: T | undefined; readonly to?: T | undefined; readonly at?: Amount | undefined }
