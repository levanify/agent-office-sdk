import { taking, defineEdit, isRefusal, placeFrom, record, UserText } from '@office/core'
import { SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNameTooLong } from '../../changing/writing.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { sheetReasons, whyNotName, whyPivot, whyStructure } from '../../changing/sheet-names.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfName } from '../../model/place.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const renameSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'renameSheet',
  version: 1,
  role: 'editor',
  says: 'Give a sheet another name. Formulas that use it follow',
  input: taking({ sheet: SheetName, name: SheetName }),
  stored: record({ sheet: SheetId, name: UserText }),
  refuses: sheetReasons,
  resolve: (book, { sheet, name }) => {
    const id = sheetSaid(book, sheet)
    return isRefusal(id) ? id : { sheet: id, name: words(name) }
  },
  check: (book, { sheet: id, name }) => {
    const sheet = book.sheet(id)
    return sheet === undefined
      ? missing('That sheet')
      : saysNo(
          whyStructure(book.structure, 'rename') ??
            whyNotName(book, name, sheet) ??
            whyPivot(book, sheet) ??
            whyNameTooLong(book, sheet, name),
        )
  },
  touches: (_book, { sheet, name }) => [
    { writes: placeFrom(`${sheet}/name`), what: 'content' },
    { writes: placeOfName(name), what: 'content' },
  ],
  apply: (book, { sheet, name }) =>
    undoable(book, (to) => {
      to.rename(sheet, { name, visibility: to.sheet(sheet).visibility })
    }),
  example: { sheet: 'Revenue', name: 'Income' },
})
