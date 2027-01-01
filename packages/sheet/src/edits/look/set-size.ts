import { visibility } from '../../model/line-visibility.ts'
import { taking, Amount, defineEdit, isRefusal, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { RangeAddress } from '../../changing/inputs.ts'
import { amount } from '../../changing/lasting.ts'
import { fittedColumns } from '../../changing/fit-columns.ts'
import { changeLines, linesCheck, linesTouches, widthOfPoints } from '../../changing/line-sizes.ts'
import { columnRuns, columnsIn, rowRuns } from '../../changing/new-keys.ts'
import { ColumnRuns, RowRuns } from '../../changing/runs.ts'
import { linesSaid } from '../../changing/said-lines.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Lines = Schema.Union([RangeAddress, Schema.Array(RangeAddress).check(Schema.isMinLength(1))])
export const setSize = defineEdit<WorkbookReader, Workbook>()({
  name: 'setSize',
  version: 1,
  role: 'editor',
  says: 'Set the height of rows or the width of columns, in points, or fit them to what they hold',
  input: taking({
    rows: Schema.optional(Lines).annotate({ description: 'Such as Revenue!5:7' }),
    columns: Schema.optional(Lines).annotate({ description: 'Such as Revenue!B:C' }),
    size: Schema.Union([
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_800)),
      Schema.Literal('fit'),
    ]),
  }),
  stored: record({
    sheet: SheetId,
    rows: Schema.optional(RowRuns),
    columns: Schema.optional(ColumnRuns),
    size: Schema.Union([Amount, Schema.Literal('fit')]),
  }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { rows, columns, size }) => {
    if ((rows === undefined) === (columns === undefined)) return refuse('invalid', 'Name either rows or columns')
    const way = rows === undefined ? ('columns' as const) : ('rows' as const),
      said = linesSaid(book, rows ?? columns ?? '', way)
    if (isRefusal(said)) return said
    if (rows !== undefined && size !== 'fit' && size > 409.5)
      return refuse('invalid', 'A row is at most 409.5 points high')
    if (columns !== undefined && size !== 'fit' && widthOfPoints(book, size) > 255)
      return refuse('invalid', 'A column is at most as wide as 255 digits')
    const stored = size === 'fit' ? size : amount(size)
    return way === 'rows'
      ? { sheet: said.sheet.id, rows: rowRuns(said.sheet.rows, said.spans), size: stored }
      : { sheet: said.sheet.id, columns: columnRuns(said.sheet.columns, said.spans), size: stored }
  },
  check: linesCheck,
  touches: (_book, lines) => linesTouches(lines),
  apply: (book, { size, ...lines }) =>
    undoable(book, (to) => {
      const widths =
        size === 'fit' && lines.columns !== undefined
          ? fittedColumns(book, to.sheet(lines.sheet), columnsIn(lines.columns))
          : undefined
      changeLines(to, lines, ({ size: _old, measured: _measured, ...line }, key, way) => {
        const next = size === 'fit' ? widths?.get(key) : way === 'row' ? size : widthOfPoints(book, size)
        return {
          ...(size === 0 ? visibility(line, { manual: true }) : line),
          ...(next === undefined ? {} : { size: amount(next) }),
        }
      })
    }),
  example: { columns: 'Revenue!B:C', size: 72 },
})
