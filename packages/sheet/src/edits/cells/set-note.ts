import { defineEdit, isRefusal, record, UserText } from '@office/core'
import { z } from 'zod'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { CellAddress } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { saysNo } from '../../changing/refusing.ts'
import { locateCell } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import { ColumnKey, RowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfCell, placeOfNote } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setNote = defineEdit<WorkbookReader, Workbook>()({
  name: 'setNote', version: 1, role: 'editor', says: 'Put a note on a cell, or take it away with null. A note holds no replies. For a discussion, use addComment',
  input: z.strictObject({ cell: CellAddress, text: z.string().min(1).max(32_000).nullable() }),
  stored: record({ sheet: SheetId, row: RowKey, column: ColumnKey, text: UserText.nullable(), by: UserText }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { cell, text }, { author }) => { const found = locateCell(book, cell); return isRefusal(found) ? found : { sheet: found.sheet.id, row: found.area.fromRow, column: found.area.fromColumn, text: text === null ? null : words(text), by: words(author) } },
  check: (book, { sheet, row, column }) => within(hereOf(book, sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }), 'That cell', (here) => saysNo(whyProtected(here.sheet, 'objects', 'changing notes'))),
  touches: (_book, { sheet, row, column }) => [{ writes: placeOfNote(sheet, row, column), what: 'content' }, { uses: placeOfCell(sheet, row, column), what: 'existence' }],
  apply: (book, { sheet, row, column, text, by }) => undoable(book, (to) => {
    const { notes } = to.sheet(sheet).parts, here = notes.find((n) => n.row === row && n.column === column), next = text === null ? undefined : { row, column, text, by: here?.by ?? by, ours: true }
    to.part(sheet, 'notes', here === undefined ? (next === undefined ? notes : [...notes, next]) : notes.flatMap((n) => (n === here ? (next === undefined ? [] : [next]) : [n])))
  }),
  example: { cell: 'Revenue!C12', text: 'Includes the new region' },
})
