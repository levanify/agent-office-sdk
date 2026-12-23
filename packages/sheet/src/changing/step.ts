import { RangePolicy } from '../model/range-policy.ts'
import { z } from 'zod'
import { Amount, KeptXml, UserText, lastingText, type LastingTextSchema, listOf, record } from '@office/core'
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
  Pivot,
  Page,
  Protection,
  SheetParts,
  Sparkline,
  Table,
  View,
} from '../model/sheet-parts.ts'
import { CellStyle } from '../model/style.ts'
import { wentFields } from './went.ts'
import { Calculation, Structure, DefinedName, OutsideBook, visibilities } from '../model/workbook.ts'

export const Content = record({
  typed: Typed.optional(),
  rich: RichText.optional(),
  formula: StoredFormula.optional(),
  result: Result.optional(),
  spilledFrom: record({ row: RowKey, column: ColumnKey }).optional(),
})
export type Content = z.infer<typeof Content>
export const CellWas = record({
  row: RowKey,
  column: ColumnKey,
  content: Content.optional(),
  style: Index.optional(),
  absent: z.enum(['content', 'style', 'both']).optional(),
})
export type CellWas = z.infer<typeof CellWas>
export const StyledCells = record({ styles: listOf(CellStyle), cells: listOf(CellWas) })
export const SizeWas = record({
  size: Amount.optional(),
  measured: z.literal(true).optional(),
  hidden: z.boolean(),
  filtered: z.boolean().optional(),
  manuallyHidden: z.literal(true).optional(),
  closedLevels: Amount.optional(),
  level: Amount,
  folded: z.boolean(),
  look: CellStyle.optional(),
})
export type SizeWas = z.infer<typeof SizeWas>

const swapOf = <T extends z.ZodType>(item: T) =>
  record({ from: item.optional(), to: item.optional(), at: Amount.optional() })
const items = <const Name extends string, T extends z.ZodType>(name: Name, item: T) =>
  record({ do: z.literal(name), sheet: SheetId, items: listOf(swapOf(item)) })
const one = <const Name extends string, T extends z.ZodType>(name: Name, item: T) =>
  record({ do: z.literal(name), sheet: SheetId, from: item, to: item })
const Standard = record({ standardWidth: Amount, standardHeight: Amount })
const Self = record({ name: UserText, visibility: z.enum(visibilities) })
export const SheetWhole = z.lazy(() =>
  record({
    id: SheetId,
    name: UserText,
    visibility: z.enum(visibilities),
    part: UserText.optional(),
    parts: SheetParts,
    rows: runsOf(RowKey),
    columns: runsOf(ColumnKey),
    rowSizes: listOf(record({ row: RowKey, size: SizeWas })),
    columnSizes: listOf(record({ column: ColumnKey, size: SizeWas })),
    content: StyledCells,
  }),
)
export type SheetWhole = z.infer<typeof SheetWhole>

export const PictureBytes: LastingTextSchema<'PictureBytes'> = lastingText('PictureBytes', 70_000_000)
export const Step = z.lazy(() =>
  z.discriminatedUnion('do', [
    record({ do: z.literal('cells'), sheet: SheetId, styles: listOf(CellStyle), cells: listOf(CellWas) }),
    record({ do: z.literal('rowsIn'), sheet: SheetId, before: RowKey, rows: runsOf(RowKey) }),
    record({
      do: z.literal('rowsOut'),
      sheet: SheetId,
      rows: runsOf(RowKey),
      fill: runsOf(RowKey),
      forget: z.boolean(),
    }),
    record({ do: z.literal('columnsIn'), sheet: SheetId, before: ColumnKey, columns: runsOf(ColumnKey) }),
    record({
      do: z.literal('columnsOut'),
      sheet: SheetId,
      columns: runsOf(ColumnKey),
      fill: runsOf(ColumnKey),
      forget: z.boolean(),
    }),
    record({
      do: z.literal('rowSizes'),
      sheet: SheetId,
      items: listOf(record({ row: RowKey, from: SizeWas.optional(), to: SizeWas.optional() })),
    }),
    record({
      do: z.literal('columnSizes'),
      sheet: SheetId,
      items: listOf(record({ column: ColumnKey, from: SizeWas.optional(), to: SizeWas.optional() })),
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
    one('filter', Filter.nullable()),
    one('view', View),
    one('page', Page),
    one('rangePolicies', listOf(RangePolicy)),
    one('protection', Protection.nullable()),
    one('standard', Standard),
    one('self', Self),
    record({
      do: z.literal('sheetIn'),
      copied: z.literal(true).optional(),
      sheet: SheetWhole,
      after: SheetId.nullable(),
    }),
    record({ do: z.literal('sheetOut'), copied: z.literal(true).optional(), sheet: SheetId }),
    record({ do: z.literal('sheetMoved'), sheet: SheetId, after: SheetId.nullable() }),
    record({ do: z.literal('names'), items: listOf(swapOf(DefinedName)) }),
    record({ do: z.literal('structure'), from: Structure.nullable(), to: Structure.nullable() }),
    record({ do: z.literal('calculation'), from: Calculation, to: Calculation }),
    record({ do: z.literal('outside'), items: listOf(swapOf(OutsideBook)) }),
    record({ do: z.literal('title'), from: UserText, to: UserText }),
    record({ do: z.literal('comments'), items: listOf(swapOf(Comment)) }),
    record({ do: z.literal('citedLinks'), items: listOf(swapOf(Link)) }),
    record({
      do: z.literal('results'),
      sheet: SheetId,
      cells: listOf(record({ row: RowKey, column: ColumnKey, value: Scalar.optional(), reads: UserText.optional() })),
    }),
    record({ do: z.literal('picture'), path: UserText, to: PictureBytes.optional() }),
    record({ do: z.literal('kept'), path: UserText, from: KeptXml.optional(), to: KeptXml.optional() }),
    record({ do: z.literal('sources'), items: listOf(swapOf(Source)) }),
    record({ do: z.literal('went'), ...wentFields() }),
  ]),
)
export type Step = z.infer<typeof Step>
export const Steps = record({ steps: listOf(Step), origin: z.literal('setHyperlink').optional() })
export type Steps = z.infer<typeof Steps>
export type Swap<T> = { readonly from?: T | undefined; readonly to?: T | undefined; readonly at?: Amount | undefined }
