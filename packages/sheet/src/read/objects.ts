import { refuse, type CellReply, type Place, type Refusal } from '@office/core'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, cellReply } from './cell-reply.ts'
import type { ContentAsk } from './content.ts'
import { Marks } from './marks.ts'
import { cellName, filledBox, notThere, spotAt } from './places.ts'

interface CellObject {
  readonly id: Place
  readonly kind: 'cell'
  readonly place: string
  readonly cell: CellReply
  readonly numberFormat: string
}
export interface ObjectPage {
  readonly objects: readonly CellObject[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
export function objectsOf(book: WorkbookReader, { place, after, limit }: ContentAsk): ObjectPage | Refusal {
  const first = book.sheets.find((s) => s.visibility === 'visible') ?? book.sheets[0]
  const spot = place === undefined ? first === undefined ? undefined : { sheet: first, box: filledBox(first), whole: 'cells' } : spotAt(book, place)
  if (spot === undefined) return notThere(book, place ?? 'the first sheet')
  const { sheet, box } = spot, used = filledBox(sheet)
  const width = (spot.whole === 'cells' ? box.toColumn : Math.min(box.toColumn, Math.max(used.toColumn, box.fromColumn))) - box.fromColumn + 1
  const height = (spot.whole === 'cells' ? box.toRow : Math.min(box.toRow, Math.max(used.toRow, box.fromRow))) - box.fromRow + 1
  const count = width * height, offset = Number(after ?? 0)
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= count) return refuse('invalid', 'Continue with the cursor from the previous page')
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 500) return refuse('invalid', 'Choose between one and 500 objects')
  const marks = new Map<Place, string>(), making = new Marks(book), objects: CellObject[] = [], end = Math.min(count, offset + limit)
  for (let index = offset; index < end; index++) {
    const row = box.fromRow + Math.floor(index / width), column = box.fromColumn + index % width, r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column)
    if (r === undefined || c === undefined) return refuse('deleted', 'The cell is outside the sheet')
    const at = { sheet, row, column }, cell = cellAt(at), id = placeOfCell(sheet.id, r, c), mark = making.of(id)
    if (mark !== undefined) marks.set(id, mark)
    objects.push({ kind: 'cell', id, place: cellName(sheet, row, column), cell: cellReply(book, at, cell), numberFormat: book.style(cell?.style ?? 0).numberFormat })
  }
  return { objects, marks, ...(end < count ? { next: String(end) } : {}) }
}
