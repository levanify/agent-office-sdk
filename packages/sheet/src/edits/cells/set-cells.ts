import { defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { z } from 'zod'
import { blockedPaste } from '../../calculator/checked-paste.ts'
import { CellAddress, LinksMayGo, Values } from '../../changing/inputs.ts'
import { mayGo, writtenOn } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { growTables, putWrites } from '../../changing/put-writes.ts'
import { Arriving } from '../../changing/table-growth.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locateCell } from '../../changing/where.ts'
import { saysNo } from '../../changing/refusing.ts'
import { keysAcross, keysDown, widthOf, writesFrom, Writes } from '../../changing/writes.ts'
import { whyNotWrite, writeReasons } from '../../changing/writing.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'setCells',
  version: 1,
  role: 'editor',
  says: 'Write values and formulas, beginning at one cell and going right and down',
  input: z.strictObject({
    at: CellAddress,
    values: Values,
    validate: z
      .boolean()
      .optional()
      .describe('true refuses a value that breaks the choice list or input rule of its cell'),
    linksMayGo: LinksMayGo,
  }),
  stored: record({ sheet: SheetId, writes: Writes, linksMayGo: MayGo.optional() }),
  refuses: writeReasons,
  resolve: (book, { at, values, linksMayGo, validate }, { later }) => {
    const found = locateCell(book, at)
    if (isRefusal(found)) return found
    const { sheet, box } = found,
      writes = writesFrom(book, values, {
        sheet: sheet.id,
        rows: keysDown(sheet, box.fromRow, values.length),
        columns: keysAcross(sheet, box.fromColumn, widthOf(values)),
        later,
      })
    if (isRefusal(writes)) return writes
    const blocked = validate === true ? blockedPaste(book, sheet, writes) : undefined
    if (blocked !== undefined) return refuse('invalid', blocked)
    return { sheet: sheet.id, writes, ...mayGo(book, linksMayGo, writtenOn(sheet, writes), later) }
  },
  check: (book, { sheet, writes, linksMayGo }) => saysNo(whyNotWrite(book, sheet, writes, { linksMayGo })),
  touches: (book, { sheet, writes }) => {
    const touches = new Touches(book)
    touches.contents(
      sheet,
      writes.map((w) => coming(w.row, w.column, w.content)),
      'may grow',
    )
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, writes }) =>
    undoable(book, (to) => {
      const arriving = Arriving.of(to.sheet(sheet), writes)
      putWrites(to, sheet, writes)
      growTables(to, sheet, arriving)
    }),
  example: {
    at: 'Revenue!C12',
    values: [
      ['Services', 120],
      [{ kind: 'date', date: '2026-12-31' }, '=C10*2'],
    ],
  },
})
