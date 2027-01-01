import { taking, defineEdit, isRefusal, placeFrom, record, refuse, splitFields } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { lastingScalar } from '../../changing/lasting.ts'
import { growTables, putWrites } from '../../changing/put-writes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { planSplit } from '../../model/split-fields.ts'
import { locate, locateCell } from '../../changing/where.ts'
import { Arriving } from '../../changing/table-growth.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { Writes } from '../../changing/writes.ts'
import { whyNotWrite, writeReasons } from '../../changing/writing.ts'
import { columnLetters, readSpot, writeBox } from '../../model/address.ts'
import { ColumnKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfCell } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const splitText = defineEdit<WorkbookReader, Workbook>()({
  name: 'splitText',
  version: 1,
  role: 'editor',
  says: 'Split a text column into literal fields. Preview with fetch object and split. Double quotes protect delimiters by default',
  input: taking({ ...splitFields.fields, range: RangeAddress, overwrite: Schema.optional(Schema.Boolean) }),
  stored: record({ sheet: SheetId, source: ColumnKey, writes: Writes }),
  refuses: writeReasons,
  resolve: (book, { range, overwrite, ...options }) => {
    const from = locate(book, range)
    if (isRefusal(from)) return from
    const destination = options.destination
    const to =
      destination === undefined || readSpot(destination)?.sheet === undefined
        ? undefined
        : locateCell(book, destination)
    if (isRefusal(to)) return to
    if (to !== undefined && to.sheet.id !== from.sheet.id)
      return refuse('invalid', 'Choose a destination on the source sheet')
    const plan = planSplit(
      from.sheet,
      from.box,
      to === undefined ? options : { ...options, destination: writeBox(to.box) },
    )
    if (isRefusal(plan)) return plan
    const { sheet, source, fields } = plan,
      blocked = fields.find((f) => f.collision)
    if (blocked !== undefined && overwrite !== true)
      return refuse(
        'invalid',
        columnLetters(blocked.column) + blocked.row + ' is occupied. Preview the fields or choose an empty destination',
      )
    const writes = fields.map(({ r, c, text }) => ({
      row: r,
      column: c,
      content: text === '' ? {} : { typed: lastingScalar(text) },
    }))
    return { sheet: sheet.id, source, writes }
  },
  check: (book, { sheet, writes }) => saysNo(whyNotWrite(book, sheet, writes)),
  touches: (book, { sheet, source, writes }) => {
    const touches = new Touches(book)
    for (const row of new Set(writes.map((w) => w.row))) touches.uses(placeOfCell(sheet, row, source), 'content')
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
  example: { range: 'Revenue!A1', delimiter: ' ', destination: 'Revenue!J1' },
})
