import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { SheetName } from '../../changing/inputs.ts'
import { pageAfter } from '../../changing/page-change.ts'
import { PageInput } from '../../changing/page-input.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNoCells } from '../../changing/writing.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Page } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const fields = [
  'landscape',
  'paper',
  'scale',
  'fitWide',
  'fitTall',
  'margins',
  'header',
  'footer',
  'printAreas',
  'repeatRows',
  'repeatColumns',
  'rowBreaks',
  'columnBreaks',
  'centredAcross',
  'centredDown',
  'gridLines',
  'headings',
  'overThenDown',
] as const
export const setPageSetup = defineEdit<WorkbookReader, Workbook>()({
  name: 'setPageSetup',
  version: 1,
  role: 'editor',
  says: 'Change how a sheet prints. What you leave out stays',
  input: taking(Schema.Struct({ ...PageInput.fields, sheet: SheetName }).fields),
  stored: record({ sheet: SheetId, page: Page, changes: listOf(Schema.Literals(fields)) }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { sheet, ...said }) => {
    const id = sheetSaid(book, sheet),
      on = isRefusal(id) ? undefined : book.sheet(id)
    if (isRefusal(id)) return id
    if (on === undefined) return missing('That sheet')
    const page = pageAfter(book, on, said)
    if (isRefusal(page)) return page
    const changes = fields.filter((f) => JSON.stringify(page[f]) !== JSON.stringify(on.parts.page[f]))
    return changes.length === 0 ? refuse('invalid', 'The sheet prints like this already') : { sheet: id, page, changes }
  },
  check: (book, { sheet }) => {
    const on = book.sheet(sheet)
    return on === undefined ? missing('That sheet') : saysNo(whyNoCells(book, on))
  },
  touches: (_book, { sheet, changes }) => {
    const [first = 'landscape', ...rest] = changes
    return [
      { writes: placeFrom(`${sheet}/page/${first}`), what: 'format' },
      ...rest.map((f) => ({ writes: placeFrom(`${sheet}/page/${f}`), what: 'format' as const })),
    ]
  },
  apply: (book, { sheet, page, changes }) =>
    undoable(book, (to) => {
      const wanted = new Set<string>(changes),
        now = to.sheet(sheet).parts.page
      to.part(
        sheet,
        'page',
        Schema.decodeUnknownSync(Page)(Object.fromEntries(fields.map((f) => [f, wanted.has(f) ? page[f] : now[f]]))),
      )
    }),
  example: {
    sheet: 'Revenue',
    direction: 'landscape',
    fitWide: 1,
    fitTall: 0,
    footer: { left: 'Confidential', right: 'Page {page} of {pages}' },
  },
})
