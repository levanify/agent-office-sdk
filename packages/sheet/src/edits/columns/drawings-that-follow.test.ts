import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { isRefusal, type Context } from '@office/core'
import { writtenWorkbook } from '../../calculator/written-workbook.ts'
import { columnPixels, digitOf } from '../../model/column-width.ts'
import { columnKey, rowKey } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Drawing } from '../../model/sheet-parts.ts'
import { setHidden } from '../look/set-hidden.ts'
import { setSize } from '../look/set-size.ts'
import { putBack } from '../undo/put-back.ts'
import { insertColumns } from './insert-columns.ts'

let made = 0
const context: Context = {
  ids: { next: () => `n${++made}` },
  author: 'u_1',
  now: '2026-12-19T00:00:00.000Z',
  linked: () => undefined,
  upload: () => undefined,
}
const pixel = 9_525
function withPicture(follows: 'both' | 'place' | 'nothing'): Workbook {
  const book = writtenWorkbook({ sheets: { Sheet: { A1: 1, C3: 2 } } }),
    [sheet] = book.sheets
  if (sheet === undefined) throw new Error('There is no sheet')
  const from = { row: rowKey(2), column: columnKey(3), right: 12 * pixel + 1, down: 4 * pixel },
    to = { row: rowKey(9), column: columnKey(5), right: 30 * pixel + 1, down: 7 * pixel }
  book.putPart(sheet.id, 'drawings', [
    Schema.decodeUnknownSync(Drawing)({ id: 'g_1', anchor: { from, to, follows }, kind: 'picture', name: 'Picture 1' }),
  ])
  return book
}
function frame(book: Workbook): { readonly left: number; readonly width: number; readonly columnLeft: number } {
  const [sheet] = book.sheets,
    anchor = sheet?.parts.drawings[0]?.anchor,
    digit = digitOf(book.style(0).font)
  if (sheet === undefined || anchor?.to === undefined) throw new Error('The picture is gone')
  const start = (column: number): number =>
    Array.from({ length: column - 1 }, (_, i) =>
      sheet.columnSizes.get(sheet.columns.keyAt(i + 1) ?? columnKey(0)),
    ).reduce(
      (sum, size) =>
        sum + (size?.hidden === true ? 0 : columnPixels(size?.size ?? sheet.parts.standardWidth, digit) * pixel),
      0,
    )
  const at = (corner: typeof anchor.from): number => start(sheet.columns.positionOf(corner.column) ?? 0) + corner.right,
    left = at(anchor.from)
  return { left, width: at(anchor.to) - left, columnLeft: start(sheet.columns.positionOf(columnKey(3)) ?? 0) }
}
const steps = [
  ['insertColumns', insertColumns, { before: 'Sheet!B:B', count: 1 }],
  ['setSize', setSize, { columns: 'Sheet!B:B', size: 200 }],
  ['setHidden', setHidden, { columns: 'Sheet!B:B', hidden: true }],
] as const

describe('a picture when a column before it changes', () => {
  for (const follows of ['both', 'place', 'nothing'] as const)
    for (const [name, edit, input] of steps)
      it(`S04 keeps its size and its place, follows ${follows}, ${name}`, () => {
        const book = withPicture(follows),
          anchor = JSON.stringify(book.sheets[0]?.parts.drawings),
          was = frame(book)
        book.beginBatch()
        const prepared = edit.prepare(book, input, context),
          undo = isRefusal(prepared) ? prepared : prepared.run(book)
        if (isRefusal(undo)) throw new Error(undo.message)
        const now = frame(book)
        expect(now.columnLeft).not.toBe(was.columnLeft)
        expect(now.width).toBe(was.width)
        expect(now.left - was.left).toBe(follows === 'nothing' ? 0 : now.columnLeft - was.columnLeft)
        const ready = putBack.confirm(book, undo.recorded)
        expect(isRefusal(ready) ? ready : isRefusal(ready.run(book))).toBe(false)
        expect(JSON.stringify(book.sheets[0]?.parts.drawings)).toBe(anchor)
      })
})
