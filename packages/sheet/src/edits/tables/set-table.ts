import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { hereOf, spotsIn } from '../../changing/edit-parts.ts'
import { rowsFreed } from '../../changing/released-rows.ts'
import { As, LinksMayGo, RangeAddress } from '../../changing/inputs.ts'
import { lastingScalar, without, words } from '../../changing/lasting.ts'
import { linksGo } from '../../changing/links-go.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import {
  shapeOf,
  type TableShape,
  nextTableName,
  putTable,
  putTotals,
  columnHeaded,
  shownHeading,
  tableById,
  TableLook,
  tableNamed,
  tableReasons,
  totalKinds,
  whyNotTable,
  whyNoTotals,
} from '../../changing/table-shape.ts'
import { newEdges } from '../../changing/table-growth.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { whyNotWrite } from '../../changing/writing.ts'
import type { Box } from '../../model/address.ts'
import { areaIn, everyCell } from '../../model/boxes.ts'
import { tableBox, type TableBox } from '../../model/table-area.ts'
import { Area } from '../../model/cell.ts'
import { ColumnKey, SheetId, TableId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfTable } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { undoable } from '../undo/put-back.ts'

const Stored = record({
  sheet: SheetId,
  id: TableId,
  fresh: Schema.Boolean,
  name: UserText,
  area: Schema.optional(Area),
  headings: Schema.Boolean,
  filter: Schema.optional(Schema.Boolean),
  look: TableLook,
  noTotals: Schema.optional(Schema.Boolean),
  totals: Schema.optional(listOf(record({ column: ColumnKey, kind: Schema.Literals(totalKinds) }))),
  headingsMayBecomeText: Schema.optional(Schema.Boolean),
  linksMayGo: Schema.optional(MayGo),
  as: Schema.optional(UserText),
})
type Stored = typeof Stored.Type
const knownTable = (book: WorkbookReader, { sheet, id }: Stored): TableBox | undefined => {
  const old = tableById(book, sheet, id)
  return old === undefined ? undefined : tableBox(old.sheet, old.table)
}
function plannedShape(book: WorkbookReader, stored: Stored): TableShape | undefined {
  const { sheet: id, area, headings, totals, noTotals } = stored,
    sheet = book.sheet(id),
    box = area === undefined ? undefined : hereOf(book, id, area)?.box
  return sheet === undefined || (area !== undefined && box === undefined)
    ? undefined
    : shapeOf(sheet, knownTable(book, stored), {
        box,
        headings,
        totals: totals !== undefined ? 'new' : noTotals === true ? 'gone' : 'as they are',
      })
}
const sides = ['fromRow', 'toRow', 'fromColumn', 'toColumn'] as const
const writtenBoxes = ({ totals }: Stored, { total, gained, cleared, headed }: TableShape): readonly Box[] => [
  ...cleared,
  ...headed,
  ...(total !== undefined && totals !== undefined ? [total] : gained),
]
export const setTable = defineEdit<WorkbookReader, Workbook>()({
  name: 'setTable',
  version: 1,
  role: 'editor',
  says: 'Make a table of cells, or change one: its name, range, total row and look',
  input: taking({
    table: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)).annotate({
        description: 'The name of the table to change. Left out, this makes a new one',
      }),
    ),
    range: Schema.optional(
      RangeAddress.annotate({ description: 'All its cells with the headings, without the total row' }),
    ),
    name: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300))),
    headings: Schema.optional(
      Schema.Boolean.annotate({ description: 'Whether the first row holds headings. true is the default' }),
    ),
    totals: Schema.optional(
      Schema.Union([Schema.Literal(false), Schema.Record(Schema.String, Schema.Literals(totalKinds))]).annotate({
        description: 'The total row, such as {"Value":"sum"}. false removes it',
      }),
    ),
    filter: Schema.optional(Schema.Boolean),
    style: Schema.optional(
      Schema.String.check(Schema.isMaxLength(60)).annotate({
        description: 'A table style of Excel, such as TableStyleMedium2. An empty text takes the style away',
      }),
    ),
    firstColumn: Schema.optional(Schema.Boolean),
    lastColumn: Schema.optional(Schema.Boolean),
    bandedRows: Schema.optional(Schema.Boolean),
    bandedColumns: Schema.optional(Schema.Boolean),
    headingsMayBecomeText: Schema.optional(Schema.Boolean),
    linksMayGo: LinksMayGo,
    as: Schema.optional(As),
  }),
  stored: Stored,
  refuses: tableReasons,
  resolve: (
    book,
    {
      table,
      range,
      name,
      headings,
      totals,
      filter,
      headingsMayBecomeText,
      linksMayGo,
      as,
      style,
      bandedRows,
      bandedColumns,
      firstColumn,
      lastColumn,
    },
    { ids, later },
  ) => {
    const old = table === undefined ? undefined : tableNamed(book, table),
      at = range === undefined ? undefined : locate(book, range)
    if (table !== undefined && old === undefined)
      return refuse('deleted', `There is no table ${table}. The outline shows the tables`)
    if (isRefusal(at)) return at
    if (old === undefined && at === undefined) return refuse('invalid', 'Name the range of the new table')
    const on = old?.sheet ?? at?.sheet
    if (on === undefined || (at !== undefined && at.sheet.id !== on.id))
      return refuse('invalid', 'A table stays on its sheet')
    const asked = totals === undefined || totals === false ? [] : [...new Map(Object.entries(totals))],
      known = old?.table,
      kinds: { readonly column: typeof ColumnKey.Type; readonly kind: (typeof totalKinds)[number] }[] = []
    for (const [heading, kind] of asked) {
      const inRange = columnHeaded(on, at?.box, heading),
        column = known !== undefined && isRefusal(inRange) ? shownHeading(on, known, heading) : inRange
      if (isRefusal(column)) return column
      kinds.push({ column, kind })
    }
    return {
      sheet: on.id,
      id: known?.id ?? Schema.decodeUnknownSync(TableId)(`b_${seedFrom(ids)}`),
      fresh: known === undefined,
      name: words(name ?? known?.name ?? nextTableName(book)),
      ...(at === undefined ? {} : { area: at.area }),
      headings: headings ?? known?.headings ?? true,
      ...(filter === undefined ? {} : { filter }),
      look: Schema.decodeUnknownSync(TableLook)(
        without({ look: style, firstColumn, lastColumn, rowStripes: bandedRows, columnStripes: bandedColumns }),
      ),
      ...(totals === false ? { noTotals: true } : totals === undefined ? {} : { totals: kinds }),
      ...(headingsMayBecomeText === true ? { headingsMayBecomeText } : {}),
      ...mayGo(book, linksMayGo, [{ sheet: on, box: everyCell }], later),
      ...(as === undefined ? {} : { as: words(as) }),
    }
  },
  check: (book, stored) => {
    const { sheet: id, id: own, fresh, name, area, headings, headingsMayBecomeText, linksMayGo } = stored,
      sheet = book.sheet(id),
      known = knownTable(book, stored),
      range = area === undefined ? undefined : hereOf(book, id, area),
      shape = plannedShape(book, stored)
    if (sheet === undefined || (!fresh && known === undefined) || (area !== undefined && range === undefined))
      return missing(fresh ? 'That range' : 'That table')
    if (shape === undefined) return missing('That range')
    if (
      known !== undefined &&
      range !== undefined &&
      (range.box.fromRow !== known.box.fromRow || (known.table.totals && range.box.toRow !== known.lastData))
    )
      return refuse(
        'in_the_way',
        known.table.totals
          ? 'Remove the total row first, then change the rows of the table'
          : 'The headings of a table stay in their row. Change where it ends, or remove the table and make a new one',
      )
    if (known !== undefined && known.table.headings !== headings)
      return refuse('heading', 'A table keeps its headings. Remove the table, and make a new one')
    return saysNo(
      whyNotTable(
        book,
        { sheet, box: shape.data },
        { whole: shape.whole, headings, name, headingsMayBecomeText, ...(fresh ? {} : { own }) },
      ) ??
        whyNoTotals(sheet, shape) ??
        whyNotWrite(
          book,
          id,
          writtenBoxes(stored, shape).flatMap((box) => spotsIn(sheet, box)),
          { linksMayGo },
        ),
    )
  },
  touches: (book, stored) => {
    const { sheet: id, id: own, area, name, totals, filter } = stored,
      touches = new Touches(book),
      sheet = book.sheet(id),
      known = knownTable(book, stored),
      shape = plannedShape(book, stored)
    if (sheet === undefined || shape === undefined) return touches.done({ uses: placeFrom(id), what: 'existence' })
    const reached = known === undefined ? [shape.whole] : [shape.whole, known.box],
      { total, cleared, gained, headed } = shape
    touches.boxes(sheet, reached, 'writes', 'format')
    touches.boxes(
      sheet,
      reached.map((box) => ({ ...box, toRow: box.fromRow })),
      'writes',
      'meaning',
    )
    if (total !== undefined) touches.boxes(sheet, gained, 'writes', 'content')
    touches.contents(
      id,
      [...cleared, ...headed].flatMap((box) => spotsIn(sheet, box)).map((s) => coming(s.row, s.column, undefined)),
    )
    if (total !== undefined && totals !== undefined)
      touches.contents(
        id,
        spotsIn(sheet, total).map((s) => coming(s.row, s.column, { typed: lastingScalar(0) })),
      )
    if (area !== undefined) {
      touches.boxes(sheet, [shape.data], 'uses', 'existence')
      touches.boxes(sheet, [{ ...shape.data, toRow: shape.data.fromRow }], 'writes', 'content')
    }
    const reshaped = known === undefined || sides.some((side) => shape.whole[side] !== known.box[side])
    if (reshaped) touches.boxes(sheet, newEdges(shape.whole, known?.box, total !== undefined), 'uses', 'content')
    if (known !== undefined && (reshaped || area !== undefined)) touches.writes(placeOfTable(id, own), 'meaning')
    if (known !== undefined) touches[known.table.name === name ? 'uses' : 'writes'](placeOfTable(id, own), 'existence')
    if (known !== undefined && (filter !== undefined || (area !== undefined && reshaped)))
      touches.writes(placeFrom(`${id}/filter/${own}`), 'content')
    if (known?.table.filter !== undefined && (area !== undefined || filter === false))
      touches.take(rowsFreed(sheet, known.table))
    return touches.done({ uses: placeFrom(id), what: 'existence' })
  },
  apply: (book, stored) =>
    undoable(book, (to) => {
      const { sheet: id, id: own, name, headings, filter, look, noTotals, totals, as } = stored,
        sheet = book.sheet(id),
        known = knownTable(book, stored),
        shape = plannedShape(book, stored),
        area =
          shape === undefined || sheet === undefined
            ? undefined
            : areaIn(sheet, known?.table.totals === true ? shape.whole : shape.data)
      if (sheet === undefined || shape === undefined || area === undefined) return
      linksGo(to, id, writtenBoxes(stored, shape))
      if (noTotals === true && known?.table.totals === true) putTotals(to, id, own, undefined)
      else
        for (const { row, column } of shape.cleared.flatMap((box) => spotsIn(sheet, box)))
          to.content(id, row, column, undefined)
      putTable(to, id, {
        id: own,
        name,
        area,
        headings,
        filter: filter ?? (known === undefined || known.table.filter !== undefined),
        look,
      })
      if (totals !== undefined) putTotals(to, id, own, new Map(totals.map((t) => [t.column, t.kind])))
      if (as !== undefined) book.name({ as, kind: 'other', sheet: id, id: name })
    }),
  example: { range: 'Revenue!A15:C17', name: 'Headcount' },
})
