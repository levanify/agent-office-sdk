import { taking, defineEdit, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { words } from '../../changing/lasting.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const rename = defineEdit<WorkbookReader, Workbook>()({
  name: 'rename',
  version: 1,
  role: 'editor',
  says: 'Give the file another title',
  input: taking({ title: Schema.String.check(Schema.isMaxLength(200)) }),
  stored: record({ title: UserText }),
  refuses: ['empty'],
  resolve: (_book, { title }) =>
    title.trim() === '' ? refuse('empty', 'A file needs a title') : { title: words(title.trim()) },
  check: () => undefined,
  touches: () => [{ writes: placeFrom('title'), what: 'content' }],
  apply: (book, { title }) =>
    undoable(book, (to) => {
      to.title(title)
    }),
  example: { title: 'Budget 2027' },
})
