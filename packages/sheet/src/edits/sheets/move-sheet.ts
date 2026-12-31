import { whyStructure } from '../../changing/sheet-names.ts'
import { taking, defineEdit, isRefusal, record } from '@office/core'
import { Schema } from 'effect'
import { SheetName } from '../../changing/inputs.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { afterPosition, sheetSaid } from '../../changing/sheet-inputs.ts'
import { whyNotShift } from '../../changing/holds-positions.ts'
import { sheetMoves } from '../../changing/sheet-spans.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const moveSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'moveSheet',
  version: 1,
  role: 'editor',
  says: 'Put a sheet at another place among the sheets',
  input: taking({
    sheet: SheetName,
    position: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)).annotate({ description: 'From 1, as the tabs stand' }),
  }),
  stored: record({ sheet: SheetId, after: Schema.NullOr(SheetId) }),
  refuses: ['deleted', 'unsupported', 'not_allowed'],
  resolve: (book, { sheet, position }) => {
    const id = sheetSaid(book, sheet),
      after = isRefusal(id) ? id : afterPosition(book, position, id)
    return isRefusal(id) ? id : isRefusal(after) ? after : { sheet: id, after }
  },
  check: (book, { sheet }) =>
    book.sheet(sheet) === undefined
      ? missing('That sheet')
      : saysNo(whyStructure(book.structure, 'move') ?? whyNotShift(book)),
  touches: (book, { sheet, after }) => sheetMoves(book, sheet, after),
  apply: (book, { sheet, after }) =>
    undoable(book, (to) => {
      to.moveSheet(sheet, after)
    }),
  example: { sheet: 'Revenue', position: 2 },
})
