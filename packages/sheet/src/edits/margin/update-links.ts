import { defineEdit } from '@office/core'
import { linksThere, UpdateInput, UpdatedLinks, updatedLinks } from '@office/draw'
import { linkedTouches, putLinks, whyNotLinked, withPlaces } from '../../changing/linked-cells.ts'
import { writeReasons } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const updateLinks = defineEdit<WorkbookReader, Workbook>()({
  name: 'updateLinks', version: 1, role: 'editor', says: 'Take the newest numbers from the files that this workbook links to',
  input: UpdateInput,
  stored: UpdatedLinks,
  refuses: writeReasons,
  resolve: updatedLinks,
  check: (book, { links }) => linksThere(book, links.map((l) => l.id)) ?? whyNotLinked(book, withPlaces(book, links), true),
  touches: (book, { links }) => linkedTouches(book, withPlaces(book, links)),
  apply: (book, { links }) => undoable(book, (to) => { putLinks(to, withPlaces(book, links)) }),
  example: { links: 'all' },
})
