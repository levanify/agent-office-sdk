import { taking, Amount, defineEdit, isRefusal, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { changeGroups, groupTouches } from '../../changing/groups.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { amount } from '../../changing/lasting.ts'
import { linesCheck } from '../../changing/line-sizes.ts'
import { columnRuns, rowRuns } from '../../changing/new-keys.ts'
import { ColumnRuns, RowRuns } from '../../changing/runs.ts'
import { linesSaid } from '../../changing/said-lines.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Lines = Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMinLength(1))])
export const setGroup = defineEdit<WorkbookReader, Workbook>()({
  name: 'setGroup',
  version: 1,
  role: 'editor',
  says: 'Group rows or columns so that they can be folded. Level 0 takes them out of every group',
  input: taking({
    rows: Schema.optional(Lines).annotate({ description: 'Such as Revenue!5:7' }),
    columns: Schema.optional(Lines).annotate({ description: 'Such as Revenue!B:C' }),
    level: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(0))),
    closed: Schema.optional(Schema.Boolean).annotate({ description: 'true folds the group, false opens it' }),
  }),
  stored: record({
    sheet: SheetId,
    rows: Schema.optional(RowRuns),
    columns: Schema.optional(ColumnRuns),
    level: Schema.optional(Amount),
    closed: Schema.optional(Schema.Boolean),
  }),
  refuses: ['deleted', 'not_allowed', 'too_deep'],
  resolve: (book, { rows, columns, level, closed }) => {
    if ((rows === undefined) === (columns === undefined)) return refuse('invalid', 'Name either rows or columns')
    if (level === undefined && closed === undefined)
      return refuse('invalid', 'Say the level, or whether the group is closed')
    if (level !== undefined && level > 7) return refuse('too_deep', 'Excel files hold at most seven levels of groups')
    const way = rows === undefined ? ('columns' as const) : ('rows' as const),
      said = linesSaid(book, rows ?? columns ?? '', way)
    if (isRefusal(said)) return said
    const rest = {
      sheet: said.sheet.id,
      ...(level === undefined ? {} : { level: amount(level) }),
      ...(closed === undefined ? {} : { closed }),
    }
    return way === 'rows'
      ? { ...rest, rows: rowRuns(said.sheet.rows, said.spans) }
      : { ...rest, columns: columnRuns(said.sheet.columns, said.spans) }
  },
  check: linesCheck,
  touches: groupTouches,
  apply: (book, group) => undoable(book, (to) => changeGroups(to, group)),
  example: { rows: 'Revenue!3:6', level: 1, closed: true },
})
