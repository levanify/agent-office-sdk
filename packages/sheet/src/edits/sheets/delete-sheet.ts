import { taking, defineEdit, isRefusal, record, refuse } from '@office/core'
import { dropSheet } from '../../changing/drop-sheet.ts'
import { SheetName } from '../../changing/inputs.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { lastSeen, sheetReasons, whyPivot, whyStructure } from '../../changing/sheet-names.ts'
import { sheetGoes } from '../../changing/sheet-spans.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteSheet',
  version: 1,
  role: 'editor',
  says: 'Delete a sheet. Formulas on other sheets that use it show #REF!',
  input: taking({ sheet: SheetName }),
  stored: record({ sheet: SheetId }),
  refuses: sheetReasons,
  resolve: (book, { sheet }) => {
    const id = sheetSaid(book, sheet)
    return isRefusal(id) ? id : { sheet: id }
  },
  check: (book, { sheet: id }) => {
    const sheet = book.sheet(id)
    if (sheet === undefined) return missing('That sheet')
    return lastSeen(book, sheet)
      ? refuse('last_sheet', 'This is the last sheet that can be seen. Add or show another one first')
      : saysNo(whyStructure(book.structure, 'delete') ?? whyPivot(book, sheet))
  },
  touches: (book, { sheet }) => sheetGoes(book, sheet),
  apply: (book, { sheet }) =>
    undoable(book, (to) => {
      dropSheet(to, sheet)
    }),
  example: { sheet: 'Costs' },
})
