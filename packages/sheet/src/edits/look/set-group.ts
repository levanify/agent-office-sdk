import { Amount, defineEdit, isRefusal, record, refuse } from '@office/core'
import { z } from 'zod'
import { closeGroup } from '../../changing/groups.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { amount } from '../../changing/lasting.ts'
import { changeLines, linesCheck, linesTouches } from '../../changing/line-sizes.ts'
import { columnRuns, rowRuns } from '../../changing/new-keys.ts'
import { ColumnRuns, RowRuns } from '../../changing/runs.ts'
import { linesSaid } from '../../changing/said-lines.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Lines = z.union([RangeAddress, z.array(RangeAddress).min(1)])
export const setGroup = defineEdit<WorkbookReader, Workbook>()({
  name: 'setGroup', version: 1, role: 'editor', says: 'Group rows or columns so that they can be folded. Level 0 takes them out of every group',
  input: z.strictObject({ rows: Lines.optional().describe('Such as Revenue!5:7'), columns: Lines.optional().describe('Such as Revenue!B:C'), level: z.int().min(0).optional(), closed: z.boolean().optional().describe('true folds the group, false opens it') }),
  stored: record({ sheet: SheetId, rows: RowRuns.optional(), columns: ColumnRuns.optional(), level: Amount.optional(), closed: z.boolean().optional() }),
  refuses: ['deleted', 'not_allowed', 'too_deep'],
  results: 'not read',
  resolve: (book, { rows, columns, level, closed }) => {
    if ((rows === undefined) === (columns === undefined)) return refuse('invalid', 'Name either rows or columns')
    if (level === undefined && closed === undefined) return refuse('invalid', 'Say the level, or whether the group is closed')
    if (level !== undefined && level > 7) return refuse('too_deep', 'Excel files hold at most seven levels of groups')
    const way = rows === undefined ? 'columns' as const : 'rows' as const, said = linesSaid(book, rows ?? columns ?? '', way)
    if (isRefusal(said)) return said
    const rest = { sheet: said.sheet.id, ...(level === undefined ? {} : { level: amount(level) }), ...(closed === undefined ? {} : { closed }) }
    return way === 'rows' ? { ...rest, rows: rowRuns(said.sheet.rows, said.spans) } : { ...rest, columns: columnRuns(said.sheet.columns, said.spans) }
  },
  check: linesCheck,
  touches: (_book, lines) => linesTouches(lines),
  apply: (book, { level, closed, ...lines }) => undoable(book, (to) => {
    changeLines(to, lines, (size) => ({ ...size, level: level ?? size.level, hidden: closed ?? size.hidden }))
    if (closed !== undefined) closeGroup(to, lines, closed)
  }),
  example: { rows: 'Revenue!3:6', level: 1, closed: true },
})
