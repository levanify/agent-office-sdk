import { taking, defineEdit, isRefusal, record, UserText } from '@office/core'
import { Schema } from 'effect'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { CellAddress } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { saysNo } from '../../changing/refusing.ts'
import { locateCell } from '../../changing/where.ts'
import { spotName, whyProtected } from '../../changing/writing.ts'
import { ColumnKey, RowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { commentOn, commentStays } from '../../model/comment-place.ts'
import { placeOfCell, placeOfNote } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setNote = defineEdit<WorkbookReader, Workbook>()({
  name: 'setNote',
  version: 1,
  role: 'editor',
  says: 'Put a note on a cell, or take it away with null. A note holds no replies. For a discussion, use addComment',
  input: taking({
    cell: CellAddress,
    text: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(32_000))),
  }),
  stored: record({ sheet: SheetId, row: RowKey, column: ColumnKey, text: Schema.NullOr(UserText), by: UserText }),
  refuses: ['deleted', 'not_allowed', 'in_the_way'],
  resolve: (book, { cell, text }, { author, authorName }) => {
    const found = locateCell(book, cell)
    return isRefusal(found)
      ? found
      : {
          sheet: found.sheet.id,
          row: found.area.fromRow,
          column: found.area.fromColumn,
          text: text === null ? null : words(text),
          by: words(authorName ?? author),
        }
  },
  check: (book, { sheet, row, column, text }) =>
    within(
      hereOf(book, sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
      'That cell',
      (here) => {
        const comment = text === null ? undefined : commentOn(book, { sheet, row, column })
        return saysNo<'not_allowed' | 'in_the_way'>(
          whyProtected(here.sheet, 'objects', 'changing notes') ??
            (comment === undefined
              ? undefined
              : { reason: 'in_the_way', message: commentStays(spotName(here.sheet, { row, column }), comment) }),
        )
      },
    ),
  touches: (_book, { sheet, row, column }) => [
    { writes: placeOfNote(sheet, row, column), what: 'content' },
    { uses: placeOfCell(sheet, row, column), what: 'existence' },
  ],
  apply: (book, { sheet, row, column, text, by }) =>
    undoable(book, (to) => {
      const { notes } = to.sheet(sheet).parts,
        here = notes.find((n) => n.row === row && n.column === column),
        next = text === null ? undefined : { row, column, text, by: here?.by ?? by, ours: true }
      to.part(
        sheet,
        'notes',
        here === undefined
          ? next === undefined
            ? notes
            : [...notes, next]
          : notes.flatMap((n) => (n === here ? (next === undefined ? [] : [next]) : [n])),
      )
    }),
  example: { cell: 'Revenue!C12', text: 'Includes the new region' },
})
