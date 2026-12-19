import { defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { z } from 'zod'
import { CellAddress } from '../../changing/inputs.ts'
import { amount, lastingScalar, words } from '../../changing/lasting.ts'
import { pivotReport } from '../../model/pivot-report.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { same } from '../../changing/same.ts'
import { tableById, tableNamed } from '../../changing/table-shape.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locateCell } from '../../changing/where.ts'
import { type Write, Writes } from '../../changing/writes.ts'
import { whyNotWrite, writeReasons } from '../../changing/writing.ts'
import { areaIn, boxIn, contains, crosses } from '../../model/boxes.ts'
import type { Area, Scalar } from '../../model/cell.ts'
import { SheetId, type ColumnKey } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea, placeOfTable } from '../../model/place.ts'
import { aggregations, Pivot, pivotGrouping } from '../../model/sheet-parts.ts'
import { tableBoxes } from '../../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const field = z.string().min(1).max(255).optional()
const windowOfDates = z.strictObject({ field: z.string().min(1).max(255), from: z.string().date(), through: z.string().date() }).nullable().optional()
const selection = z.strictObject({ field: z.string().min(1).max(255), members: z.array(z.union([z.string().max(32767), z.number(), z.boolean(), z.null()])).min(1).max(1000) }).nullable().optional()
const matches = (area: Area, here: Area): boolean => area.fromRow === here.fromRow && area.fromColumn === here.fromColumn
const atAnchor = (sheet: SheetReader, here: Area): Pivot | undefined => sheet.parts.pivots?.find(({ area }) => matches(area, here))
function output(sheet: SheetReader, area: Area, cells: readonly (readonly Scalar[])[], keep?: Area): readonly Write[] {
  const box = boxIn(sheet, area), retained = keep === undefined ? undefined : boxIn(sheet, keep), writes: Write[] = []
  if (box === undefined) return writes
  for (let r = box.fromRow; r <= box.toRow; r++) {
    const row = sheet.rows.keyAt(r)
    if (row === undefined) continue
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const column = sheet.columns.keyAt(c)
      if (column === undefined || retained !== undefined && r <= retained.toRow && c <= retained.toColumn) continue
      const value = cells[r - box.fromRow]?.[c - box.fromColumn] ?? null
      writes.push({ row, column, content: value === null ? {} : { typed: lastingScalar(value) } })
    }
  }
  return writes
}

export const setPivot = defineEdit<WorkbookReader, Workbook>()({
  name: 'setPivot', version: 1, role: 'editor', says: 'Summarize a named table by two fields. Give just the top left cell to refresh, or remove to clear the summary',
  input: z.strictObject({ ...pivotGrouping, dateWindow: windowOfDates, filter: selection, at: CellAddress, source: field, rows: field, columns: field, values: field, aggregate: z.enum(aggregations).optional(), remove: z.boolean().optional() }),
  stored: record({ sheet: SheetId, old: Pivot.optional(), next: Pivot.optional(), writes: Writes }),
  refuses: [...writeReasons, 'too_large', 'in_the_way', 'changed_since'],
  resolve: (book, { at, source, rows, columns, values, aggregate, remove, rowDates, columnDates, rowOrder, showAs, filter, dateWindow }) => {
    const found = locateCell(book, at)
    if (isRefusal(found)) return found
    const { sheet, area, box } = found, old = atAnchor(sheet, area)
    if (remove) return old === undefined ? missing('The pivot') : { sheet: sheet.id, old, writes: output(sheet, old.area, []) }
    const from = source === undefined ? old === undefined ? undefined : tableById(book, old.source, old.table) : tableNamed(book, source)
    if (from === undefined) return source === undefined && old !== undefined ? missing('The source table') : refuse('invalid', 'Name an existing source table')
    const select = (name: string | undefined, previous: ColumnKey | undefined) => name === undefined ? from.table.id === old?.table ? previous : undefined : from.table.columns.find((c) => c.name.toLowerCase() === name.toLowerCase())?.column
    const row = select(rows, old?.rows), column = select(columns, old?.columns), value = select(values, old?.values)
    if (row === undefined || column === undefined || value === undefined || row === column) return refuse('invalid', 'Select distinct row and column headings and a value field in the source table')
    const groupRows = rowDates ?? old?.rowDates, groupColumns = columnDates ?? old?.columnDates, order = rowOrder ?? old?.rowOrder
    const display = showAs ?? old?.showAs
    const filtered = filter === null ? undefined : select(filter?.field, old?.filter?.column)
    if (filter !== undefined && filter !== null && filtered === undefined) return refuse('invalid', 'Select a filter field in the source table')
    const members = filter === null ? undefined : filter?.members.map((v) => typeof v === 'number' ? amount(v) : typeof v === 'string' ? words(v) : v) ?? old?.filter?.members
    const dateField = select(dateWindow?.field, old?.dateWindow?.column)
    if (dateWindow !== undefined && dateWindow !== null && (dateField === undefined || dateWindow.from > dateWindow.through)) return refuse('invalid', 'Choose an existing date field and an end date on or after the start')
    const dates = dateWindow === undefined ? from.table.id === old?.table ? old.dateWindow : undefined : dateWindow === null || dateField === undefined ? undefined : { column: dateField, from: words(dateWindow.from), through: words(dateWindow.through) }
    const fields = {
      ...(dates === undefined ? {} : { dateWindow: dates }),
      ...(filtered === undefined || members === undefined ? {} : { filter: { column: filtered, members } }),
      ...(display === undefined || display === 'value' ? {} : { showAs: display }),
      ...(groupRows === undefined || groupRows === 'none' ? {} : { rowDates: groupRows }),
      ...(groupColumns === undefined || groupColumns === 'none' ? {} : { columnDates: groupColumns }),
      ...(order === undefined || order === 'label' ? {} : { rowOrder: order }),
      rows: row, columns: column, values: value, aggregate: aggregate ?? old?.aggregate ?? 'sum' }
    const report = pivotReport(from, fields, book.calculation.date1904)
    if (isRefusal(report)) return report
    const target = areaIn(sheet, { ...box, toRow: box.fromRow + report.cells.length - 1, toColumn: box.fromColumn + (report.cells[0]?.length ?? 0) - 1 })
    if (target === undefined) return refuse('in_the_way', 'The pivot extends beyond the worksheet')
    const next = { ...fields, table: from.table.id, source: from.sheet.id, area: target }
    const writes = [...output(sheet, target, report.cells), ...old === undefined ? [] : output(sheet, old.area, [], target)]
    return { sheet: sheet.id, old, next, writes }
  },
  check: (book, { sheet: id, old, next, writes }) => {
    const sheet = book.sheet(id), area = old?.area ?? next?.area
    if (sheet === undefined || area === undefined) return missing('The destination')
    if (!same(old, atAnchor(sheet, area))) return refuse('changed_since', 'Read the changed pivot before editing it')
    const blocked = whyNotWrite(book, id, writes, { replacing: old })
    if (blocked !== undefined) return saysNo(blocked)
    const previous = old === undefined ? undefined : boxIn(sheet, old.area)
    if (next === undefined) return undefined
    const box = boxIn(sheet, next.area)
    if (box === undefined || tableById(book, next.source, next.table) === undefined) return missing('The source or destination')
    if (tableBoxes(sheet).some((table) => crosses(table.box, box))) return refuse('in_the_way', 'Move the pivot outside the data table')
    for (const { row, column } of writes) {
      const cell = sheet.cell(row, column), r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column)
      if (r === undefined || c === undefined) return missing('A pivot cell')
      if (previous !== undefined && contains(previous, { fromRow: r, toRow: r, fromColumn: c, toColumn: c })) continue
      if (cell !== undefined && (cell.typed !== null || cell.formula !== undefined || cell.spilledFrom !== undefined)) return refuse('in_the_way', 'The pivot would cover another value. Clear the destination or choose another cell')
    }
    return undefined
  },
  touches: (book, { sheet, writes, next }) => {
    const touches = new Touches(book)
    touches.contents(sheet, writes.map((w) => coming(w.row, w.column, w.content)))
    const source = next === undefined ? undefined : tableById(book, next.source, next.table)
    if (source !== undefined) {
      touches.uses(placeOfArea(source.sheet.id, source.table.area), 'content')
      touches.uses(placeOfTable(source.sheet.id, source.table.id), 'existence')
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, old, next, writes }) => undoable(book, (to) => {
    const pivots = (to.sheet(sheet).parts.pivots ?? []).filter((p) => old === undefined || !matches(p.area, old.area))
    if (next !== undefined) pivots.push(next)
    to.part(sheet, 'pivots', pivots.length === 0 ? undefined : pivots)
    putWrites(to, sheet, writes)
  }),
  example: { at: 'Summary!B2', source: 'Sales', rows: 'Region', columns: 'Quarter', values: 'Revenue', aggregate: 'sum' },
})
