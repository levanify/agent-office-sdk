import { Schema } from 'effect'
import { Amount, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import { sizeOf } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, shownText } from './cell-reply.ts'
import { markOf } from './marks.ts'
import { boxName, placeAt, spotAt } from './places.ts'

export type ValueAt = Omit<LinkedRange, 'artifact' | 'address' | 'revision'>
const mostCells = 10_000
export function valueAt(book: WorkbookReader, address: string): ValueAt | undefined {
  const spot = spotAt(book, address),
    place = placeAt(book, address),
    mark = place === undefined ? undefined : markOf(book, place)
  if (spot === undefined || mark === undefined) return undefined
  const { sheet, box } = spot,
    { rows, columns } = sizeOf(box)
  if (rows * columns > mostCells) return undefined
  const cells = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: columns }, (_c, c) => cellAt({ sheet, row: box.fromRow + r, column: box.fromColumn + c })),
    ),
    first = cells[0]?.[0]
  const valueOf = (cell: (typeof cells)[number][number]): LinkedValue => {
    const value = shownValue(cell)
    if (value === null || typeof value === 'object' || cell?.result?.state === 'missing') return { kind: 'missing' }
    return typeof value === 'number'
      ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(value) }
      : {
          kind: 'text',
          text: Schema.decodeUnknownSync(UserText)(typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value),
        }
  }
  return {
    mark,
    at: boxName(spot),
    format: first === undefined ? undefined : book.style(first.style).numberFormat,
    formats: cells.map((line) =>
      line.map((cell) => (cell === undefined ? undefined : book.style(cell.style).numberFormat)),
    ),
    rows: cells.map((line) => line.map(valueOf)),
    shown: cells.map((line) => line.map((cell) => shownText(book, cell))),
    old: cells.some((line) =>
      line.some((cell) => cell?.result?.state === 'may_be_old' || cell?.result?.state === 'out_of_date'),
    ),
  }
}
