import { defineEdit, isRefusal, record } from '@office/core'
import { z } from 'zod'
import { RangeAddress } from '../../changing/inputs.ts'
import { removeRows } from '../../changing/lines.ts'
import { newRows, rowRuns } from '../../changing/new-keys.ts'
import { linesSaid, rowBoxes } from '../../changing/said-lines.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { shiftReasons, whyNotRemove } from '../../changing/splitting.ts'
import { closing } from '../../changing/touching.ts'
import { RowRuns, countOf } from '../../changing/runs.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteRows = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteRows', version: 1, role: 'editor', says: 'Delete whole rows. Formulas that used them show #REF!, and ranges around them shrink',
  input: z.strictObject({ rows: z.union([RangeAddress, z.array(RangeAddress).min(1)]).describe('Such as Revenue!5:7, or several on one sheet') }),
  stored: record({ sheet: SheetId, rows: RowRuns, fill: RowRuns }),
  refuses: shiftReasons,
  results: 'not read',
  resolve: (book, { rows }, { ids }) => {
    const said = linesSaid(book, rows, 'rows')
    if (isRefusal(said)) return said
    const gone = rowRuns(said.sheet.rows, said.spans)
    return { sheet: said.sheet.id, rows: gone, fill: newRows(ids, said.sheet.rows, countOf(gone)) }
  },
  check: (book, { sheet: id, rows }) => {
    const sheet = book.sheet(id), boxes = sheet === undefined ? undefined : rowBoxes(sheet, rows)
    return sheet === undefined || boxes === undefined ? missing('One of those rows') : saysNo(whyNotRemove(book, sheet, 'rows', boxes))
  },
  touches: (book, { sheet, rows }) => closing(book, sheet, rowBoxes(book.sheet(sheet), rows) ?? [], 'rows'),
  apply: (book, { sheet, rows, fill }) => undoable(book, (to) => { removeRows(to, sheet, rows, fill) }),
  example: { rows: 'Revenue!5:7' },
})
