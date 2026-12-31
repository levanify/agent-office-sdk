import { visibility } from '../../model/line-visibility.ts'
import { taking, defineEdit, isRefusal, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { changeLines, linesCheck, linesTouches } from '../../changing/line-sizes.ts'
import { columnRuns, rowRuns } from '../../changing/new-keys.ts'
import { ColumnRuns, RowRuns } from '../../changing/runs.ts'
import { linesSaid } from '../../changing/said-lines.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Lines = Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMinLength(1))])
export const setHidden = defineEdit<WorkbookReader, Workbook>()({
  name: 'setHidden',
  version: 1,
  role: 'editor',
  says: 'Hide rows or columns, or show them again',
  input: taking({
    rows: Schema.optional(Lines).annotate({ description: 'Such as Revenue!5:7' }),
    columns: Schema.optional(Lines).annotate({ description: 'Such as Revenue!B:C' }),
    hidden: Schema.Boolean,
  }),
  stored: record({
    sheet: SheetId,
    rows: Schema.optional(RowRuns),
    columns: Schema.optional(ColumnRuns),
    hidden: Schema.Boolean,
    independent: Schema.optional(Schema.Literal(true)),
  }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { rows, columns, hidden }) => {
    if ((rows === undefined) === (columns === undefined)) return refuse('invalid', 'Name either rows or columns')
    const way = rows === undefined ? ('columns' as const) : ('rows' as const),
      said = linesSaid(book, rows ?? columns ?? '', way)
    if (isRefusal(said)) return said
    return way === 'rows'
      ? { sheet: said.sheet.id, rows: rowRuns(said.sheet.rows, said.spans), independent: true as const, hidden }
      : { sheet: said.sheet.id, columns: columnRuns(said.sheet.columns, said.spans), hidden }
  },
  check: (book, lines) => linesCheck(book, lines),
  touches: (_book, lines) => linesTouches(lines),
  apply: (book, { hidden, independent, ...lines }) =>
    undoable(book, (to) => {
      changeLines(to, lines, ({ size, ...line }) =>
        visibility(
          { ...line, ...(size === undefined || (!hidden && size === 0) ? {} : { size }) },
          {
            manual: hidden && (independent === true || line.filtered !== true),
            ...(!hidden && line.filtered === true && line.manuallyHidden !== true && line.closedLevels === undefined
              ? { filtered: false }
              : {}),
          },
        ),
      )
    }),
  example: { rows: 'Revenue!5:6', hidden: true },
})
