import { refuse, type PersonId, type CellReply, type Place, type Refusal } from '@office/core'
import type { SessionRead } from '@office/draw'
import { recordedCell } from './recorded-display.ts'
import { boxName, filledBox, notThere, placeAt, spotAt } from './places.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, cellReply, withRangeAccess } from './cell-reply.ts'
import { Marks } from './marks.ts'

export interface ContentAsk extends Pick<SessionRead, 'historyDisplay'> {
  readonly editingAs?: PersonId | undefined
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly mostLetters?: number
}
export interface Content {
  readonly range: string
  readonly cells: readonly (readonly CellReply[])[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
const mostCells = 10_000
export function contentOf(
  book: WorkbookReader,
  { place, after, limit, editingAs, historyDisplay, mostLetters = Infinity }: ContentAsk,
): Content | Refusal {
  const first = book.sheets.find((s) => s.visibility === 'visible') ?? book.sheets[0],
    spot =
      place === undefined
        ? first === undefined
          ? undefined
          : { sheet: first, box: filledBox(first), whole: 'sheet' as const }
        : spotAt(book, place)
  if (spot === undefined) return notThere(book, place ?? 'the first sheet')
  const { sheet, box } = spot,
    used = filledBox(sheet),
    wide = Math.min(box.toColumn, spot.whole === 'cells' ? box.toColumn : used.toColumn),
    tall = spot.whole === 'cells' ? box.toRow : Math.min(box.toRow, Math.max(used.toRow, box.fromRow)),
    width = wide - box.fromColumn + 1
  if (width > mostCells) return refuse('invalid', `Read at most ${mostCells} columns at a time`)
  const from = after === undefined ? box.fromRow : Number(after) + 1,
    lines = Math.max(1, Math.min(limit, Math.floor(mostCells / width)))
  if (!Number.isInteger(from) || from < box.fromRow || from > tall)
    return refuse('invalid', '"after" has to be what the last page gave as "next"')
  const last = Math.min(tall, from + lines - 1),
    marks = new Map<Place, string>(),
    making = new Marks(book)
  const mark = (at: Place | undefined): void => {
    const made = at === undefined ? undefined : making.of(at)
    if (at !== undefined && made !== undefined) marks.set(at, made)
  }
  const rowAt = (r: number): readonly CellReply[] =>
    Array.from({ length: width }, (_c, c) => {
      const at = { sheet, row: r, column: box.fromColumn + c },
        cell = cellAt(at),
        row = sheet.rows.keyAt(at.row),
        column = sheet.columns.keyAt(at.column)
      if (cell !== undefined && row !== undefined && column !== undefined) mark(placeOfCell(sheet.id, row, column))
      const reply = cellReply(book, at, cell)
      return historyDisplay === undefined ? withRangeAccess(book, at, reply, editingAs) : recordedCell(reply)
    })
  const cells: (readonly CellReply[])[] = []
  let letters = 0,
    to = from - 1
  while (to < last) {
    const row = rowAt(to + 1),
      size = row.reduce((sum, cell) => (cell.state === 'empty' ? sum : sum + JSON.stringify(cell).length), 0)
    if (cells.length > 0 && letters + size > mostLetters) break
    letters += size
    cells.push(row)
    to++
  }
  const shown = {
    sheet,
    whole: 'cells' as const,
    box: { fromRow: from, toRow: to, fromColumn: box.fromColumn, toColumn: wide },
  }
  mark(placeAt(book, boxName(shown)))
  return { range: boxName(shown), cells, marks, ...(to < tall ? { next: String(to) } : {}) }
}
