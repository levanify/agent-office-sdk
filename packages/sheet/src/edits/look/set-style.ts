import { taking, defineEdit, isRefusal, record, refuse } from '@office/core'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { saysNo } from '../../changing/refusing.ts'
import { restyle, styleTouches, tooLarge } from '../../changing/restyle.ts'
import { changeFrom, StyleChange, StyleInput, whyNotFormat } from '../../changing/style-input.ts'
import { locate } from '../../changing/where.ts'
import { whyGuarded, whyProtected } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setStyle = defineEdit<WorkbookReader, Workbook>()({
  name: 'setStyle',
  version: 1,
  role: 'editor',
  says: 'Change how cells look: font, fill, borders, number format and alignment. What you leave out stays',
  input: taking({ ...StyleInput.fields, range: RangeAddress }),
  stored: record({ sheet: SheetId, area: Area, change: StyleChange }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { range, ...said }) => {
    const found = locate(book, range),
      wrong = typeof said.numberFormat === 'string' ? whyNotFormat(said.numberFormat) : undefined
    if (isRefusal(found)) return found
    if (wrong !== undefined) return wrong
    return tooLarge(found.sheet, found.box)
      ? refuse('invalid', 'That is more than 2,000,000 cells. Name whole columns instead, such as Revenue!B:C')
      : { sheet: found.sheet.id, area: found.area, change: changeFrom(said) }
  },
  check: (book, { sheet, area, change }) =>
    within(hereOf(book, sheet, area), 'That range', (here) =>
      saysNo(
        change.hidden !== undefined || change.locked !== undefined
          ? whyGuarded(here.sheet, 'changing protection flags')
          : whyProtected(here.sheet, 'formatCells', 'changing the look of cells'),
      ),
    ),
  touches: (book, { sheet, area, change }) => styleTouches(book, hereOf(book, sheet, area), change, sheet),
  apply: (book, { sheet, area, change }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here !== undefined) restyle(to, sheet, here.box, change)
    }),
  example: {
    range: 'Revenue!B3:C7',
    numberFormat: '#,##0.0',
    font: { bold: true, colour: { theme: 'accent1' } },
    borders: { bottom: 'thin' },
  },
})
