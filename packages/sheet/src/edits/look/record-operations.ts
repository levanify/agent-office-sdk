import { listOf, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { hereOf, type Here } from '../../changing/edit-parts.ts'
import { cellsIn } from '../../model/boxes.ts'
import { formattingLimit, inspectFormatting, replayInput } from '../../changing/formatting-recipe.ts'
import { columnRuns, rowRuns } from '../../changing/new-keys.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { restyle, styleTouches } from '../../changing/restyle.ts'
import { ColumnRuns, RowRuns } from '../../changing/runs.ts'
import { same } from '../../changing/same.ts'
import { changeFrom, StyleChange } from '../../changing/style-input.ts'
import { Touches } from '../../changing/touching.ts'
import { asSeen } from '../../changing/view.ts'
import { locate } from '../../changing/where.ts'
import { whyProtected, whyNoCells } from '../../changing/writing.ts'
import { Area } from '../../model/cell.ts'
import { SheetId, mostColumns } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const recorded = record({
  area: Area,
  rows: RowRuns,
  columns: ColumnRuns,
  change: StyleChange,
})
const targets = ({ sheet, box }: Here) => ({
  rows: rowRuns(sheet.rows, [[box.fromRow, box.toRow]]),
  columns: columnRuns(sheet.columns, [[box.fromColumn, box.toColumn]]),
})
export const recordOperations = defineEdit<WorkbookReader, Workbook>()({
  name: 'recordOperations',
  version: 1,
  role: 'editor',
  says: 'Replay a recorded formatting sequence at a target cell as one undoable change.',
  input: replayInput,
  stored: record({
    sheet: SheetId,
    steps: listOf(recorded).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
  }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { steps, parameters }) => {
    const inspected = inspectFormatting(steps, parameters.target)
    if (isRefusal(inspected)) return inspected
    const anchor = locate(book, parameters.target)
    if (isRefusal(anchor)) return anchor
    const sheet = anchor.sheet.id,
      seen = asSeen(book)
    const changes: (typeof recorded.Type)[] = []
    for (const item of inspected) {
      const found = locate(book, item.range)
      if (isRefusal(found)) return found
      const before = hereOf(seen, sheet, found.area)
      if (found.sheet.id !== sheet || before === undefined) return missing('A recorded destination')
      changes.push({ area: found.area, ...targets(before), change: changeFrom(item) })
    }
    return { sheet, steps: changes }
  },
  check: (book, { sheet, steps }) => {
    let total = 0
    for (const { area, rows, columns, change } of steps) {
      if (change.hidden !== undefined || change.locked !== undefined)
        return refuse('not_allowed', 'A recording only changes visual formats')
      const here = hereOf(book, sheet, area)
      if (here === undefined || !same(targets(here), { rows, columns })) return missing('A recorded destination')
      total += cellsIn(here.box)
      if (total > formattingLimit || here.box.toColumn - here.box.fromColumn + 1 === mostColumns)
        return refuse('not_allowed', 'Choose a smaller recorded destination')
      const no = saysNo(
        whyNoCells(book, here.sheet) ?? whyProtected(here.sheet, 'formatCells', 'replaying recorded formatting'),
      )
      if (no !== undefined) return no
    }
    return undefined
  },
  touches: (book, { sheet, steps }) => {
    const all = new Touches(book)
    for (const { area, change } of steps) all.take(styleTouches(book, hereOf(book, sheet, area), change, sheet))
    return all.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, steps }) =>
    undoable(book, (to) => {
      for (const { area, change } of steps) {
        const here = hereOf(book, sheet, area)
        if (here !== undefined) restyle(to, sheet, here.box, change)
      }
    }),
  example: {
    action: 'replay',
    steps: [
      { edit: 'setStyle', range: 'A1:B1', font: { bold: true } },
      { edit: 'setStyle', range: 'B2:B4', numberFormat: '0.00' },
    ],
    parameters: { target: 'Revenue!B3' },
  },
})
