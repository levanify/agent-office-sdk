import { record, type StoredEdit, ownData } from '@office/core'
import type { AxisReader, Run } from '../model/axis.ts'
import { SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { columnRuns, rowRuns } from './new-keys.ts'
import { ColumnRuns, countOf, linesOf, RowRuns } from './runs.ts'

const Rows = record({ sheet: SheetId, rows: RowRuns, fill: RowRuns }),
  Columns = record({ sheet: SheetId, columns: ColumnRuns, fill: ColumnRuns })
const readColumns = ownData(Columns)
const readRows = ownData(Rows)
type Spans = readonly (readonly [number, number])[]
interface Length {
  readonly first: number
  readonly count: number
}
function shortened(fill: readonly Length[], count: number): readonly Length[] {
  const out: Length[] = []
  let left = count
  for (const run of fill) {
    if (left <= 0) break
    out.push({ ...run, count: Math.min(left, run.count) })
    left -= run.count
  }
  return out
}
function left<Name extends string>(
  axis: AxisReader<Name>,
  runs: readonly Run<Name>[],
  runsFor: (spans: Spans) => readonly Run<Name>[],
): readonly Run<Name>[] | undefined {
  const spans = linesOf(axis, runs),
    some = runsFor(spans)
  return some.length === 0 || countOf(some) === countOf(runs) ? undefined : some
}
export function whatIsLeft(book: WorkbookReader, edit: StoredEdit): StoredEdit | undefined {
  if (edit.edit === 'deleteRows') {
    const { sheet: id, rows, fill } = readRows(edit.recorded),
      axis = book.sheet(id)?.rows,
      some = axis === undefined ? undefined : left(axis, rows, (spans) => rowRuns(axis, spans))
    return some === undefined
      ? undefined
      : {
          ...edit,
          recorded: readRows({ sheet: id, rows: some, fill: shortened(fill, countOf(some)) }),
        }
  }
  if (edit.edit === 'deleteColumns') {
    const { sheet: id, columns, fill } = readColumns(edit.recorded),
      axis = book.sheet(id)?.columns,
      some = axis === undefined ? undefined : left(axis, columns, (spans) => columnRuns(axis, spans))
    return some === undefined
      ? undefined
      : {
          ...edit,
          recorded: readColumns({
            sheet: id,
            columns: some,
            fill: shortened(fill, countOf(some)),
          }),
        }
  }
  return undefined
}
