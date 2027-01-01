import { taking, defineEdit, isRefusal, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { findName } from '../../changing/name-rules.ts'
import { comingOf, putNames, spillingNow } from '../../changing/names-that-grow.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { Touches } from '../../changing/touching.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfDefined } from '../../model/place.ts'
import type { DefinedName, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const without = (book: WorkbookReader, name: string, sheet: SheetId | undefined): readonly DefinedName[] => {
  const old = findName(book, name, sheet)
  return book.names.filter((n) => n !== old)
}

export const deleteName = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteName',
  version: 1,
  role: 'editor',
  says: 'Delete a name. Formulas that use it show #NAME?',
  input: taking({
    name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)),
    sheet: Schema.optional(SheetName).annotate({ description: 'When the name belongs to one sheet' }),
  }),
  stored: record({ name: UserText, sheet: Schema.optional(SheetId) }),
  refuses: ['deleted'],
  resolve: (book, { name, sheet }) => {
    const id = sheet === undefined ? undefined : sheetSaid(book, sheet)
    return isRefusal(id) ? id : { name: words(name), ...(id === undefined ? {} : { sheet: id }) }
  },
  check: (book, { name, sheet }) =>
    findName(book, name, sheet) === undefined
      ? refuse('deleted', `There is no name ${name}${sheet === undefined ? ' for the whole file' : ' for that sheet'}`)
      : undefined,
  touches: (book, { name, sheet }) => {
    const touches = new Touches(book),
      place = placeOfDefined(name)
    touches.writes(place, 'content')
    touches.writes(place, 'existence')
    for (const [id, coming] of comingOf(spillingNow(book, name, without(book, name, sheet))))
      touches.contents(id, coming)
    return touches.done({ writes: place, what: 'content' })
  },
  apply: (book, { name, sheet }) =>
    undoable(book, (to) => {
      putNames(to, name, without(book, name, sheet))
    }),
  example: { name: 'Rate' },
})
