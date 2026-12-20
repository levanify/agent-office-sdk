import { lower } from '@office/draw'
import { boxIn, crosses } from '../model/boxes.ts'
import type { Scalar } from '../model/cell.ts'
import { pivotSource } from '../model/pivot-source.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { failures, Range } from '../values/value.ts'
import type { Desk } from '../values/desk.ts'

const matches = (a: Scalar, b: Scalar): boolean => typeof a === 'string' && typeof b === 'string' ? lower(a) === lower(b) : a === b

export function visiblePivotValue(desk: Desk, book: WorkbookReader, sheet: SheetReader, where: Range, measure: string, pairs: readonly (readonly [string, Scalar])[]): Scalar {
  const reports = sheet.parts.pivots?.flatMap((pivot) => {
    const box = boxIn(sheet, pivot.area)
    return box !== undefined && crosses(where, box) ? [{ pivot, box }] : []
  }) ?? []
  const found = reports[0]
  if (found === undefined) {
    const saved = sheet.parts.savedRowReports?.flatMap((report) => {
      const area = boxIn(sheet, report.area)
      return area !== undefined && crosses(where, area) ? [{ report, area }] : []
    }) ?? []
    const first = saved[0]
    if (first !== undefined && saved.length === 1) {
      const { report, area } = first, range = desk.range(where.sheet, area.fromRow, area.fromColumn, area.toRow, area.toColumn)
      if (!(range instanceof Range) || range.columns !== 2 || range.rows !== report.members + Number(report.total) + 1 || !matches(report.caption, desk.read(range, 0, 1))) return desk.onlyExcelKnows()
      if (!matches(measure, report.caption) && !matches(measure, report.measure)) return failures.reference
      const pair = pairs[0]
      if (pair === undefined) return report.total ? desk.read(range, range.rows - 1, 1) ?? 0 : failures.reference
      if (pairs.length !== 1 || !matches(pair[0], report.field)) return failures.reference
      desk.spend(report.members)
      for (let row = 1; row <= report.members; row++) if (matches(pair[1], desk.read(range, row, 0))) return desk.read(range, row, 1) ?? 0
      return failures.reference
    }
    if (book.keptPaths.some((path) => path.includes('/pivotTables/'))) return desk.onlyExcelKnows()
    return failures.reference
  }
  if (reports.length !== 1) return failures.reference
  const { pivot, box } = found, source = pivotSource(book, pivot)
  if (source === undefined) return failures.reference
  const range = desk.range(where.sheet, box.fromRow, box.fromColumn, box.toRow, box.toColumn)
  if (!(range instanceof Range)) return failures.reference
  const name = pivot.expression?.name ?? source.table.columns.find((c) => c.column === pivot.values)?.name
  if (name === undefined || !matches(measure, name) && !matches(measure, desk.read(range, 0, 0))) return failures.reference
  let r = range.rows - 1, c = range.columns - 1
  for (const [field, item] of pairs) {
    const key = source.table.columns.find((column) => matches(column.name, field))?.column
    if (key !== pivot.rows && key !== pivot.columns) return failures.reference
    const vertical = key === pivot.rows, end = vertical ? range.rows - 1 : range.columns - 1
    if ((vertical ? r : c) !== end) return failures.reference
    desk.spend(end)
    let index = vertical ? 2 : 1
    for (; index < end; index++) if (matches(item, vertical ? desk.read(range, index, 0) : desk.read(range, 1, index))) break
    if (index === end) return failures.reference
    if (vertical) r = index
    else c = index
  }
  return desk.read(range, r, c) ?? 0
}
