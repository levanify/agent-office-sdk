import { isRefusal } from '@office/core'
import { lower } from '@office/draw'
import { boxIn, crosses } from '../model/boxes.ts'
import type { Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import { pivotReport } from '../model/pivot-report.ts'
import { pivotSource } from '../model/pivot-source.ts'
import { isWide, nameOfValue, rowFieldsOf, valuesOf } from '../model/pivot-fields.ts'
import type { Pivot } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { failures, Range } from '../values/value.ts'
import type { Desk } from '../values/desk.ts'

const matches = (a: Scalar, b: Scalar): boolean =>
  typeof a === 'string' && typeof b === 'string' ? lower(a) === lower(b) : a === b

interface WidePivot {
  readonly pivot: Pivot
  readonly source: NonNullable<ReturnType<typeof pivotSource>>
  readonly range: Range
}
function wideValue(
  desk: Desk,
  book: WorkbookReader,
  { pivot, source, range }: WidePivot,
  measure: string,
  pairs: readonly (readonly [string, Scalar])[],
): Scalar {
  const report = pivotReport(source, pivot, book.calculation.date1904)
  if (isRefusal(report)) return failures.reference
  const title = (column: ColumnKey): string | undefined => source.table.columns.find((c) => c.column === column)?.name,
    keyOf = (field: string): ColumnKey | undefined => source.table.columns.find((c) => matches(c.name, field))?.column,
    values = valuesOf(pivot),
    fields = rowFieldsOf(pivot),
    { lines = [], across = [] } = report,
    named = values.findIndex((v) => matches(measure, nameOfValue(v, title))),
    value = named === -1 ? values.findIndex((v) => matches(measure, title(v.column) ?? null)) : named,
    asked = new Map(pairs.map(([field, item]) => [keyOf(field), item])),
    path = fields.slice(0, [...asked.keys()].filter((k) => k !== pivot.columns).length)
  if (value === -1 || asked.size !== pairs.length || asked.has(undefined) || path.some((field) => !asked.has(field)))
    return failures.reference
  desk.spend(lines.length + across.length)
  const row = lines.findIndex(
      (line) =>
        line.path.length === path.length &&
        path.every((field, i) => matches(asked.get(field) ?? null, line.path[i] ?? '(blank)')),
    ),
    wanted = pivot.columns === undefined ? undefined : asked.get(pivot.columns),
    column = across.findIndex(
      (a) =>
        a.value === value &&
        (wanted === undefined ? a.label === undefined : a.label !== undefined && matches(wanted, a.label ?? '(blank)')),
    )
  return row === -1 || column === -1
    ? failures.reference
    : (desk.read(range, report.headings + row, report.labels + column) ?? 0)
}

export function visiblePivotValue(
  desk: Desk,
  book: WorkbookReader,
  sheet: SheetReader,
  where: Range,
  measure: string,
  pairs: readonly (readonly [string, Scalar])[],
): Scalar {
  const reports =
    sheet.parts.pivots?.flatMap((pivot) => {
      const box = boxIn(sheet, pivot.area)
      return box !== undefined && crosses(where, box) ? [{ pivot, box }] : []
    }) ?? []
  const found = reports[0]
  if (found === undefined) {
    const saved =
      sheet.parts.savedRowReports?.flatMap((report) => {
        const area = boxIn(sheet, report.area)
        return area !== undefined && crosses(where, area) ? [{ report, area }] : []
      }) ?? []
    const first = saved[0]
    if (first !== undefined && saved.length === 1) {
      const { report, area } = first,
        range = desk.range(where.sheet, area.fromRow, area.fromColumn, area.toRow, area.toColumn)
      if (
        !(range instanceof Range) ||
        range.columns !== 2 ||
        range.rows !== report.members + Number(report.total) + 1 ||
        !matches(report.caption, desk.read(range, 0, 1))
      )
        return desk.onlyExcelKnows()
      if (!matches(measure, report.caption) && !matches(measure, report.measure)) return failures.reference
      const pair = pairs[0]
      if (pair === undefined) return report.total ? (desk.read(range, range.rows - 1, 1) ?? 0) : failures.reference
      if (pairs.length !== 1 || !matches(pair[0], report.field)) return failures.reference
      desk.spend(report.members)
      for (let row = 1; row <= report.members; row++)
        if (matches(pair[1], desk.read(range, row, 0))) return desk.read(range, row, 1) ?? 0
      return failures.reference
    }
    if (book.keptPaths.some((path) => path.includes('/pivotTables/'))) return desk.onlyExcelKnows()
    return failures.reference
  }
  if (reports.length !== 1) return failures.reference
  const { pivot, box } = found,
    source = pivotSource(book, pivot)
  if (source === undefined) return failures.reference
  const range = desk.range(where.sheet, box.fromRow, box.fromColumn, box.toRow, box.toColumn)
  if (!(range instanceof Range)) return failures.reference
  if (isWide(pivot)) return wideValue(desk, book, { pivot, source, range }, measure, pairs)
  const name = pivot.expression?.name ?? source.table.columns.find((c) => c.column === pivot.values)?.name
  if (
    name === undefined ||
    (!matches(measure, name) && !matches(measure, pivot.valueName ?? null) && !matches(measure, desk.read(range, 0, 0)))
  )
    return failures.reference
  let r = range.rows - 1,
    c = range.columns - 1
  for (const [field, item] of pairs) {
    const key = source.table.columns.find((column) => matches(column.name, field))?.column
    if (key !== pivot.rows && key !== pivot.columns) return failures.reference
    const vertical = key === pivot.rows,
      end = vertical ? range.rows - 1 : range.columns - 1
    if ((vertical ? r : c) !== end) return failures.reference
    desk.spend(end)
    let index = vertical ? 2 : 1
    for (; index < end; index++)
      if (matches(item, vertical ? desk.read(range, index, 0) : desk.read(range, 1, index))) break
    if (index === end) return failures.reference
    if (vertical) r = index
    else c = index
  }
  return desk.read(range, r, c) ?? 0
}
