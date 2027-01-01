import { taking, defineEdit, isRefusal, placeFrom, record } from '@office/core'
import { Schema } from 'effect'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { saysNo } from '../../changing/refusing.ts'
import { shiftCells, shiftWay } from '../../changing/shift-cells.ts'
import { shiftTouches, whyNotShiftCells } from '../../changing/shift-checks.ts'
import { shiftReasons } from '../../changing/splitting.ts'
import { locate } from '../../changing/where.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteCells',
  version: 1,
  role: 'editor',
  says: 'Delete cells, and move the cells below them up, or the cells on their right to the left',
  input: taking({ range: RangeAddress, shift: Schema.Literals(['up', 'left']) }),
  stored: record({ sheet: SheetId, area: Area, shift: Schema.Literals(['up', 'left']) }),
  refuses: shiftReasons,
  resolve: (book, { range, shift }) => {
    const found = locate(book, range)
    return isRefusal(found) ? found : { sheet: found.sheet.id, area: found.area, shift }
  },
  check: (book, { sheet, area, shift }) =>
    within(hereOf(book, sheet, area), 'That range', (here) =>
      saysNo(whyNotShiftCells(book, here.sheet, here.box, shift)),
    ),
  touches: (book, { sheet, area, shift }) => {
    const here = hereOf(book, sheet, area)
    return here === undefined
      ? [{ uses: placeFrom(sheet), what: 'existence' }]
      : shiftTouches(book, sheet, here.box, shift)
  },
  apply: (book, { sheet, area, shift }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here !== undefined) shiftCells(to, { from: sheet, to: sheet, way: shiftWay(here.box, shift) })
    }),
  example: { range: 'Revenue!B5:C5', shift: 'up' },
})
