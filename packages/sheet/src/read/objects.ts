import { recordedCell } from './recorded-display.ts'
import { expressionSteps } from './expression-steps.ts'
import { formatObjects } from './format-objects.ts'
import { inputRuleObjects } from './input-rule-objects.ts'
import { planSplit } from '../model/split-fields.ts'
import {
  isRefusal,
  refuse,
  type FilterView,
  type DuplicateKeys,
  type SplitFields,
  type CellFind,
  type CellReply,
  type Place,
  type Refusal,
  type Role,
} from '@office/core'
import { privateRows } from '../calculator/filtering.ts'
import { quotedSheet } from '../model/address.ts'
import { duplicateRows } from '../model/duplicate-rows.ts'
import { placeOfCell, placeOfRows } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, cellReply, inspectCell, withRangeAccess } from './cell-reply.ts'
import type { ContentAsk } from './content.ts'
import { Marks } from './marks.ts'
import { cellName, filledBox, notThere, spotAt } from './places.ts'

interface CellObject {
  readonly id: Place
  readonly kind: 'cell' | 'field' | 'collision'
  readonly text?: string
  readonly place: string
  readonly cell: CellReply
  readonly numberFormat: string
}
interface RowObject {
  readonly kind: 'duplicate' | 'visibleRow' | 'conditionalFormat' | 'cellFormat' | 'inputRule'
  readonly id: Place
  readonly place: string
  readonly text: string
  readonly cell?: never
  readonly numberFormat?: never
}
export interface ObjectPage {
  readonly objects: readonly (CellObject | RowObject)[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
function matches(cell: CellReply, find: CellFind): boolean {
  const value = cell.error ?? cell.value
  const raw = value === undefined || value === null ? undefined : String(value)
  const text = find.inside === 'formula' ? cell.formula : find.inside === 'shown' ? (cell.shown ?? raw) : raw
  if (text === undefined) return false
  const a = find.matchCase ? text : text.toLowerCase(),
    b = find.matchCase ? find.text : find.text.toLowerCase()
  return find.wholeCell ? a === b : a.includes(b)
}
export function objectsOf(
  book: WorkbookReader,
  {
    place,
    after,
    limit,
    find,
    split,
    duplicates,
    filterView,
    editingAs,
    role,
    historyDisplay,
  }: ContentAsk & {
    readonly role?: Role | undefined
    readonly filterView?: FilterView | undefined
    readonly duplicates?: DuplicateKeys | undefined
    readonly split?: SplitFields | undefined
    readonly find?: CellFind | undefined
  },
): ObjectPage | Refusal {
  const said = (cell: CellReply): CellReply => (historyDisplay === undefined ? cell : recordedCell(cell))
  const previews = filterView !== undefined || duplicates !== undefined || split !== undefined || find !== undefined
  if (place !== undefined && place.includes('!@formats')) {
    const formats = formatObjects(book, place, limit, after, previews)
    if (formats !== undefined) return formats
  }
  if (place !== undefined && place.includes('!@rules')) {
    const rules = inputRuleObjects(book, { place, limit, after, previews, role })
    if (rules !== undefined) return rules
  }
  if (filterView !== undefined) {
    if (place === undefined || duplicates !== undefined || split !== undefined || find !== undefined)
      return refuse('invalid', 'Use a private view on a single range')
    const where = spotAt(book, place)
    if (where === undefined) return notThere(book, place)
    const { sheet, box } = where,
      rows = privateRows(book, sheet, box, filterView)
    if (isRefusal(rows)) return rows
    const offset = Number(after ?? 0)
    if (
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      offset >= Math.max(1, rows.length) ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 500
    )
      return refuse('invalid', 'Check the page limit and cursor')
    const objects: RowObject[] = []
    for (const row of rows.slice(offset, offset + limit)) {
      const id = sheet.rows.keyAt(row)
      if (id !== undefined)
        objects.push({
          kind: 'visibleRow',
          id: placeOfRows(sheet.id, id),
          place: quotedSheet(sheet.name) + '!' + row + ':' + row,
          text: filterView.name,
        })
    }
    return { objects, marks: new Map(), ...(offset + limit < rows.length ? { next: String(offset + limit) } : {}) }
  }
  if (duplicates !== undefined) {
    if (place === undefined || split !== undefined || find !== undefined)
      return refuse('invalid', 'Choose one range without split or find')
    const where = spotAt(book, place)
    if (where === undefined) return notThere(book, place)
    const { sheet, box } = where,
      plan = duplicateRows(sheet, box, duplicates)
    if (isRefusal(plan)) return plan
    const offset = Number(after ?? 0),
      count = plan.removed.length
    if (
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      offset >= Math.max(1, count) ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 500
    )
      return refuse('invalid', 'Check the page limit and cursor')
    const address = (row: number): string => quotedSheet(sheet.name) + '!' + row + ':' + row
    const objects = plan.removed.slice(offset, offset + limit).map(({ row, id, kept }): RowObject => ({
      kind: 'duplicate',
      id: placeOfRows(sheet.id, id),
      place: address(row),
      text: address(kept),
    }))
    return { objects, marks: new Map(), ...(offset + limit < count ? { next: String(offset + limit) } : {}) }
  }
  if (split !== undefined) {
    if (place === undefined || find !== undefined) return refuse('invalid', 'Select one column without find')
    const where = spotAt(book, place)
    if (where === undefined) return notThere(book, place)
    const plan = planSplit(where.sheet, where.box, split)
    if (isRefusal(plan)) return plan
    const { sheet, fields } = plan,
      offset = Number(after ?? 0)
    if (
      !Number.isSafeInteger(offset) ||
      offset < 0 ||
      offset >= fields.length ||
      !Number.isSafeInteger(limit) ||
      limit < 1 ||
      limit > 500
    )
      return refuse('invalid', 'Check the page limit and cursor')
    const marks = new Map<Place, string>(),
      making = new Marks(book),
      objects: CellObject[] = []
    for (const { row, column, r, c, text, collision } of fields.slice(offset, offset + limit)) {
      const id = placeOfCell(sheet.id, r, c),
        mark = making.of(id),
        spot = { sheet, row, column },
        current = cellAt(spot)
      if (mark !== undefined) marks.set(id, mark)
      objects.push({
        id,
        place: cellName(sheet, row, column),
        kind: collision ? 'collision' : 'field',
        text,
        cell: said(withRangeAccess(book, spot, cellReply(book, spot, current), editingAs)),
        numberFormat: book.style(current?.style ?? 0).numberFormat,
      })
    }
    return { objects, marks, ...(offset + limit < fields.length ? { next: String(offset + limit) } : {}) }
  }
  const first = book.sheets.find((s) => s.visibility === 'visible') ?? book.sheets[0]
  const spot =
    place === undefined
      ? first === undefined
        ? undefined
        : { sheet: first, box: filledBox(first), whole: 'cells' }
      : spotAt(book, place)
  if (spot === undefined) return notThere(book, place ?? 'the first sheet')
  const { sheet, box } = spot,
    used = filledBox(sheet)
  const width =
    (spot.whole === 'cells' ? box.toColumn : Math.min(box.toColumn, Math.max(used.toColumn, box.fromColumn))) -
    box.fromColumn +
    1
  const height =
    (spot.whole === 'cells' ? box.toRow : Math.min(box.toRow, Math.max(used.toRow, box.fromRow))) - box.fromRow + 1
  const count = width * height,
    offset = Number(after ?? 0)
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= count)
    return refuse('invalid', 'Continue with the cursor from the previous page')
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 500)
    return refuse('invalid', 'Choose between one and 500 objects')
  const marks = new Map<Place, string>(),
    making = new Marks(book),
    objects: CellObject[] = []
  function* indices() {
    if (find === undefined) {
      for (let index = offset; index < count; index++) yield index
      return
    }
    const rows = [...sheet.filledRows]
      .flatMap(([key, line]) => {
        const row = sheet.rows.positionOf(key)
        return row === undefined || row < box.fromRow + Math.floor(offset / width) || row >= box.fromRow + height
          ? []
          : [{ row, line }]
      })
      .sort((a, b) => a.row - b.row)
    for (const { row, line } of rows) {
      const indices: number[] = []
      for (const key of line.keys()) {
        const column = sheet.columns.positionOf(key)
        if (column === undefined || column < box.fromColumn || column >= box.fromColumn + width) continue
        const index = (row - box.fromRow) * width + column - box.fromColumn
        if (index >= offset) indices.push(index)
      }
      yield* indices.sort((a, b) => a - b)
    }
  }
  if (find !== undefined && (find.text.length === 0 || find.text.length > 10_000))
    return refuse('invalid', 'Find between one and 10000 characters')
  for (const index of indices()) {
    const row = box.fromRow + Math.floor(index / width),
      column = box.fromColumn + (index % width),
      r = sheet.rows.keyAt(row),
      c = sheet.columns.keyAt(column)
    if (r === undefined || c === undefined) return refuse('deleted', 'The cell is outside the sheet')
    const at = { sheet, row, column },
      cell = cellAt(at),
      inspected = withRangeAccess(book, at, inspectCell(book, at, cell), editingAs),
      evaluation =
        historyDisplay === undefined &&
        place !== undefined &&
        spot.whole === 'cells' &&
        count === 1 &&
        find === undefined
          ? expressionSteps(book, at)
          : undefined,
      reply = evaluation === undefined ? inspected : { ...inspected, evaluation }
    if (find !== undefined && !matches(reply, find)) continue
    if (objects.length === limit) return { objects, marks, next: String(index) }
    const id = placeOfCell(sheet.id, r, c),
      mark = making.of(id)
    if (mark !== undefined) marks.set(id, mark)
    objects.push({
      kind: 'cell',
      id,
      place: cellName(sheet, row, column),
      cell: said(reply),
      numberFormat: book.style(cell?.style ?? 0).numberFormat,
    })
  }
  return { objects, marks }
}
