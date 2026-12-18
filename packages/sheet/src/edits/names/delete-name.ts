import { defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { findName } from '../../changing/name-rules.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteName = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteName', version: 1, role: 'editor', says: 'Delete a name. Formulas that use it show #NAME?',
  input: z.strictObject({ name: z.string().min(1).max(300), sheet: SheetName.optional().describe('When the name belongs to one sheet') }),
  stored: record({ name: UserText, sheet: SheetId.optional() }),
  refuses: ['deleted'],
  resolve: (book, { name, sheet }) => { const id = sheet === undefined ? undefined : sheetSaid(book, sheet); return isRefusal(id) ? id : { name: words(name), ...(id === undefined ? {} : { sheet: id }) } },
  check: (book, { name, sheet }) => (findName(book, name, sheet) === undefined ? refuse('deleted', `There is no name ${name}${sheet === undefined ? ' for the whole file' : ' for that sheet'}`) : undefined),
  touches: (_book, { name }) => [{ writes: placeFrom(`names/${name.toLowerCase()}`), what: 'content' }, { writes: placeFrom(`names/${name.toLowerCase()}`), what: 'existence' }],
  apply: (book, { name, sheet }) => undoable(book, (to) => { const old = findName(book, name, sheet); to.names(book.names.filter((n) => n !== old)) }),
  example: { name: 'Rate' },
})
