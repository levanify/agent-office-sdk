import { defineEdit, isRefusal, listOf, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { hereOf } from '../../changing/edit-parts.ts'
import { As, RangeAddress } from '../../changing/inputs.ts'
import { without, words } from '../../changing/lasting.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { nextTableName, putTable, putTotals, columnHeaded, shownHeading, tableById, TableLook, tableNamed, tableReasons, totalKinds, whyNotTable, whyNoTotals } from '../../changing/table-shape.ts'
import { Touches } from '../../changing/touching.ts'
import { locate } from '../../changing/where.ts'
import { tableBox } from '../../model/table-area.ts'
import { Area } from '../../model/cell.ts'
import { ColumnKey, SheetId, TableId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfTable } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { undoable } from '../undo/put-back.ts'

export const setTable = defineEdit<WorkbookReader, Workbook>()({
  name: 'setTable', version: 1, role: 'editor', says: 'Make a table of cells, or change one: its name, range, total row and look',
  input: z.strictObject({
    table: z.string().min(1).max(300).optional().describe('The name of the table to change. Left out, this makes a new one'), range: RangeAddress.optional().describe('All its cells with the headings, without the total row'), name: z.string().min(1).max(300).optional(),
    headings: z.boolean().optional().describe('Whether the first row holds headings. true is the default'), totals: z.union([z.literal(false), z.record(z.string(), z.enum(totalKinds))]).optional().describe('The total row, such as {"Value":"sum"}. false removes it'), filter: z.boolean().optional(),
    style: z.string().max(60).optional().describe('A table style of Excel, such as TableStyleMedium2. An empty text takes the style away'), firstColumn: z.boolean().optional(), lastColumn: z.boolean().optional(), bandedRows: z.boolean().optional(), bandedColumns: z.boolean().optional(), headingsMayBecomeText: z.boolean().optional(), as: As.optional(),
  }),
  stored: record({
    sheet: SheetId, id: TableId, fresh: z.boolean(), name: UserText, area: Area.optional(), headings: z.boolean(), filter: z.boolean(), look: TableLook, noTotals: z.boolean().optional(),
    totals: listOf(record({ column: ColumnKey, kind: z.enum(totalKinds) })).optional(), headingsMayBecomeText: z.boolean().optional(), as: UserText.optional(),
  }),
  refuses: tableReasons,
  resolve: (book, { table, range, name, headings, totals, filter, headingsMayBecomeText, as, style, bandedRows, bandedColumns, firstColumn, lastColumn }, { ids }) => {
    const old = table === undefined ? undefined : tableNamed(book, table), at = range === undefined ? undefined : locate(book, range)
    if (table !== undefined && old === undefined) return refuse('deleted', `There is no table ${table}. The outline shows the tables`)
    if (isRefusal(at)) return at
    if (old === undefined && at === undefined) return refuse('invalid', 'Name the range of the new table')
    const on = old?.sheet ?? at?.sheet
    if (on === undefined || at !== undefined && at.sheet.id !== on.id) return refuse('invalid', 'A table stays on its sheet')
    const asked = totals === undefined || totals === false ? [] : [...new Map(Object.entries(totals))], known = old?.table, kinds: { readonly column: z.infer<typeof ColumnKey>; readonly kind: (typeof totalKinds)[number] }[] = []
    for (const [heading, kind] of asked) {
      const column = known === undefined ? columnHeaded(on, at?.box, heading) : shownHeading(on, known, heading)
      if (isRefusal(column)) return column
      kinds.push({ column, kind })
    }
    return {
      sheet: on.id, id: known?.id ?? TableId.parse(`b_${seedFrom(ids)}`), fresh: known === undefined, name: words(name ?? known?.name ?? nextTableName(book)), ...(at === undefined ? {} : { area: at.area }), headings: headings ?? known?.headings ?? true, filter: filter ?? (known === undefined || known.filter !== undefined), look: TableLook.parse(without({ look: style, firstColumn, lastColumn, rowStripes: bandedRows, columnStripes: bandedColumns })),
      ...(totals === false ? { noTotals: true } : totals === undefined ? {} : { totals: kinds }), ...(headingsMayBecomeText === true ? { headingsMayBecomeText } : {}), ...(as === undefined ? {} : { as: words(as) }),
    }
  },
  check: (book, { sheet: id, id: own, fresh, name, area, headings, totals, headingsMayBecomeText }) => {
    const old = tableById(book, id, own), sheet = book.sheet(id), known = old === undefined ? undefined : tableBox(old.sheet, old.table), range = area === undefined ? undefined : hereOf(book, id, area)
    if (sheet === undefined || !fresh && known === undefined || area !== undefined && range === undefined) return missing(fresh ? 'That range' : 'That table')
    const box = range?.box ?? (known === undefined ? undefined : { ...known.box, toRow: known.lastData })
    if (box === undefined) return missing('That range')
    if (known !== undefined && range !== undefined && (range.box.fromRow !== known.box.fromRow || known.table.totals && range.box.toRow !== known.lastData)) return refuse('in_the_way', known.table.totals ? 'Remove the total row first, then change the rows of the table' : 'The headings of a table stay in their row. Change where it ends, or move the cells')
    if (known !== undefined && known.table.headings !== headings) return refuse('heading', 'A table keeps its headings. Remove the table, and make a new one')
    return saysNo(whyNotTable(book, { sheet, box }, { headings, name, headingsMayBecomeText, ...(fresh ? {} : { own }) }) ?? (totals !== undefined && known?.table.totals !== true ? whyNoTotals(book, sheet, box, known?.table.name ?? '') : undefined))
  },
  touches: (book, { sheet: id, id: own, area, name, totals, noTotals }) => {
    const touches = new Touches(book), old = tableById(book, id, own), range = area === undefined ? undefined : hereOf(book, id, area), known = old === undefined ? undefined : tableBox(old.sheet, old.table)
    for (const box of [range?.box, known?.box]) if (box !== undefined) { const sheet = book.sheet(id); if (sheet !== undefined) { touches.boxes(sheet, [{ ...box, toRow: box.toRow + 1 }], 'writes', 'format'); touches.boxes(sheet, [{ ...box, toRow: box.fromRow }], 'writes', 'meaning') } }
    const sheet = book.sheet(id), lowest = known?.table.totals === true ? known.box : range?.box ?? known?.box, last = lowest === undefined ? undefined : known?.table.totals === true ? lowest.toRow : lowest.toRow + 1
    if (sheet !== undefined && lowest !== undefined && last !== undefined && (totals !== undefined || noTotals === true)) touches.boxes(sheet, [{ ...lowest, fromRow: last, toRow: last }], 'writes', 'content')
    if (sheet !== undefined && range !== undefined) { touches.boxes(sheet, [range.box], 'uses', 'existence'); touches.boxes(sheet, [{ ...range.box, toRow: range.box.fromRow }], 'writes', 'content') }
    if (old !== undefined && old.table.name !== name) touches.writes(placeOfTable(id, own), 'existence')
    return touches.done({ uses: placeFrom(id), what: 'existence' })
  },
  apply: (book, { sheet: id, id: own, name, area, headings, filter, look, noTotals, totals, as }) => undoable(book, (to) => {
    const known = tableById(book, id, own), box = known === undefined ? undefined : tableBox(known.sheet, known.table), end = box === undefined || known?.table.totals !== true ? undefined : known.sheet.rows.keyAt(box.box.toRow), whole = area === undefined ? known?.table.area : end === undefined ? area : { ...area, toRow: end }
    if (whole === undefined) return
    putTable(to, id, { id: own, name, area: whole, headings, filter, look })
    if (noTotals === true && known?.table.totals === true) putTotals(to, id, own, undefined)
    if (totals !== undefined) putTotals(to, id, own, new Map(totals.map((t) => [t.column, t.kind])))
    if (as !== undefined) book.name({ as, kind: 'other', sheet: id, id: name })
  }),
  example: { range: 'Revenue!A15:C17', name: 'Headcount' },
})
