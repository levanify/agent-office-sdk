import { defineEdit } from '@office/core'
import { chartStepTouches, linksThere, UpdateInput, UpdatedLinks, updatedLinks } from '@office/draw'
import { chartsEdited, putChartStep, whyNotFollowed } from '../../changing/book-charts.ts'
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
  resolve: (book, input, context) => updatedLinks(book, input, context, chartsEdited(book)),
  check: (book, { links, charts = [] }) => linksThere(book, links.map((l) => l.id)) ?? whyNotLinked(book, withPlaces(book, links), true) ?? whyNotFollowed(book, charts),
  touches: (book, { links, charts = [] }) => { const [first, ...rest] = linkedTouches(book, withPlaces(book, links)); return [first, ...rest, ...charts.flatMap((step) => chartStepTouches(chartsEdited(book), step))] },
  apply: (book, { links, charts = [] }) => undoable(book, (to) => { putLinks(to, withPlaces(book, links)); for (const step of charts) putChartStep(to, step) }),
  example: { links: 'all' },
})
