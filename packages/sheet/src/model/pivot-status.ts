import { isRefusal, refuse, type Refusal } from '@office/core'
import { quotedSheet, writeBox } from './address.ts'
import { addressOfDrawing } from './drawing-place.ts'
import { boxIn } from './boxes.ts'
import { shownValue, type Scalar } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { Pivot, TimelineUnit } from './sheet-parts.ts'
import { pivotSource } from './pivot-source.ts'
import { tableBox } from './table-area.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'
import { fieldsOfMeasure, formulaOf } from './pivot-expression.ts'
import { valuesOf } from './pivot-fields.ts'
import { pivotReport } from './pivot-report.ts'
import { type PivotReport } from './pivot-group.ts'

export const mostCacheCells = 500_000
export interface PivotInfo extends Pick<Pivot, 'rowDates' | 'columnDates' | 'rowOrder' | 'showAs'> {
  readonly chart?: string
  readonly expression?: { readonly name: string; readonly formula: string; readonly scope: 'row' | 'group' }
  readonly filtersFrom?: string
  readonly dateWindow?: {
    readonly field: string | undefined
    readonly from: string
    readonly through: string
    readonly granularity?: TimelineUnit
  }
  readonly filter?: {
    readonly field: string | undefined
    readonly members: readonly (string | number | boolean | null)[]
  }
  readonly at: string
  readonly source: string | undefined
  readonly rows: string | undefined
  readonly columns: string | undefined
  readonly values: string | undefined
  readonly aggregate: Pivot['aggregate']
  readonly valueName?: string
  readonly moreRows?: readonly (string | undefined)[]
  readonly moreValues?: readonly {
    readonly field: string | undefined
    readonly aggregate: Pivot['aggregate']
    readonly name?: string
  }[]
  readonly layout?: Pivot['layout']
  readonly state: 'current' | 'stale' | 'unavailable'
  readonly nativeProblem?: string
}
const same = (a: Scalar, b: Scalar): boolean =>
  a === b || (typeof a === 'object' && a !== null && typeof b === 'object' && b !== null && a.error === b.error)

const isGrouped = (dates: Pivot['rowDates']): boolean => dates !== undefined && dates !== 'none'
const filtersAxis = (pivot: Pivot, column: ColumnKey): boolean =>
  (column === pivot.rows && !isGrouped(pivot.rowDates)) ||
  (column === pivot.columns && !isGrouped(pivot.columnDates)) ||
  pivot.moreRows?.includes(column) === true
interface Inspection {
  readonly info: PivotInfo
  readonly report?: PivotReport
}
export function filterOwner(book: WorkbookReader, link: NonNullable<Pivot['filtersFrom']>) {
  const sheet = book.sheet(link.sheet)
  const pivot = sheet?.parts.pivots?.find(({ area }) => area.fromRow === link.row && area.fromColumn === link.column)
  if (sheet === undefined || pivot === undefined || pivot.filtersFrom !== undefined) return undefined
  const box = boxIn(sheet, pivot.area)
  if (box === undefined) return undefined
  return {
    pivot,
    at: `${quotedSheet(sheet.name)}!${writeBox({ ...box, toRow: box.fromRow, toColumn: box.fromColumn })}`,
  }
}
function inspect(book: WorkbookReader, sheet: SheetReader, stored: Pivot): Inspection {
  const owner = stored.filtersFrom === undefined ? undefined : filterOwner(book, stored.filtersFrom)
  const pivot =
    owner === undefined ? stored : { ...stored, filter: owner.pivot.filter, dateWindow: owner.pivot.dateWindow }
  const box = boxIn(sheet, pivot.area),
    source = book.sheet(pivot.source),
    table = pivotSource(book, pivot)?.table
  const at =
    box === undefined
      ? quotedSheet(sheet.name)
      : `${quotedSheet(sheet.name)}!${writeBox({ ...box, toRow: box.fromRow, toColumn: box.fromColumn })}`
  const field = (id: ColumnKey) => table?.columns.find((column) => column.column === id)?.name
  const info = {
    ...(pivot.chart === undefined ? {} : { chart: addressOfDrawing(book, pivot.chart) ?? pivot.chart }),
    ...(pivot.expression === undefined
      ? {}
      : {
          expression: {
            name: pivot.expression.name,
            scope: pivot.expression.scope,
            formula: formulaOf(pivot.expression, field),
          },
        }),
    ...(stored.filtersFrom === undefined ? {} : { filtersFrom: owner?.at ?? 'Missing pivot' }),
    ...(pivot.dateWindow === undefined
      ? {}
      : {
          dateWindow: {
            field: field(pivot.dateWindow.column),
            from: pivot.dateWindow.from,
            through: pivot.dateWindow.through,
            ...(pivot.dateWindow.granularity === undefined ? {} : { granularity: pivot.dateWindow.granularity }),
          },
        }),
    ...(pivot.showAs === undefined ? {} : { showAs: pivot.showAs }),
    ...(pivot.filter === undefined
      ? {}
      : { filter: { field: field(pivot.filter.column), members: pivot.filter.members } }),
    ...(pivot.rowDates === undefined ? {} : { rowDates: pivot.rowDates }),
    ...(pivot.columnDates === undefined ? {} : { columnDates: pivot.columnDates }),
    ...(pivot.rowOrder === undefined ? {} : { rowOrder: pivot.rowOrder }),
    at,
    source: table?.name,
    rows: field(pivot.rows),
    columns: pivot.columns === undefined ? undefined : field(pivot.columns),
    values: field(pivot.values),
    aggregate: pivot.aggregate,
    ...(pivot.valueName === undefined ? {} : { valueName: pivot.valueName }),
    ...(pivot.moreRows === undefined ? {} : { moreRows: pivot.moreRows.map(field) }),
    ...(pivot.moreValues === undefined
      ? {}
      : {
          moreValues: pivot.moreValues.map(({ column, aggregate, name }) => ({
            field: field(column),
            aggregate,
            ...(name === undefined ? {} : { name }),
          })),
        }),
    ...(pivot.layout === undefined ? {} : { layout: pivot.layout }),
  }
  if (
    source === undefined ||
    table === undefined ||
    box === undefined ||
    (stored.filtersFrom !== undefined && (owner?.pivot.table !== stored.table || owner.pivot.source !== stored.source))
  )
    return { info: { ...info, state: 'unavailable' } }
  const report = pivotReport({ sheet: source, table }, pivot, book.calculation.date1904),
    data = tableBox(source, table)
  if (isRefusal(report) || data === undefined) return { info: { ...info, state: 'unavailable' } }
  const matches =
    report.cells.length === box.toRow - box.fromRow + 1 &&
    report.cells.every((line, i) => {
      const row = sheet.rows.keyAt(box.fromRow + i)
      return (
        row !== undefined &&
        line.length === box.toColumn - box.fromColumn + 1 &&
        line.every((expected, j) => {
          const column = sheet.columns.keyAt(box.fromColumn + j)
          return column !== undefined && same(shownValue(sheet.cell(row, column)), expected)
        })
      )
    })
  if (!matches) return { info: { ...info, state: 'stale' } }
  const count = data.lastData - data.firstData + 1
  const current = { ...info, state: 'current' } as const
  if (pivot.chart !== undefined)
    return { report, info: { ...current, nativeProblem: 'Native pivot charts are not available' } }
  if (pivot.expression !== undefined)
    return { report, info: { ...current, nativeProblem: 'Native calculated measures are not available' } }
  if (pivot.filtersFrom !== undefined)
    return { report, info: { ...current, nativeProblem: 'Native shared filters are not available' } }
  if (
    pivot.dateWindow !== undefined ||
    pivot.showAs === 'rank' ||
    pivot.showAs === 'runningTotal' ||
    (pivot.filter !== undefined && !filtersAxis(pivot, pivot.filter.column))
  )
    return { report, info: { ...current, nativeProblem: 'Native filters and derived measures are not available' } }
  if (count < 1) return { report, info: { ...current, nativeProblem: 'The table has no data rows' } }
  if (count * table.columns.length > mostCacheCells)
    return { report, info: { ...current, nativeProblem: 'The source exceeds 500,000 cache cells' } }
  if (report.ambiguousBlank)
    return { report, info: { ...current, nativeProblem: 'A field contains both a blank and the text (blank)' } }
  return { report, info: current }
}

export const pivotsOn = (book: WorkbookReader, sheet: SheetReader): readonly PivotInfo[] =>
  (sheet.parts.pivots ?? []).map((pivot) => inspect(book, sheet, pivot).info)

export interface PivotMembers {
  readonly source: SheetReader
  readonly rows: readonly RowKey[]
  readonly column: number
  readonly columns: readonly number[]
  readonly info: PivotInfo
}
export class PivotLookup {
  readonly #reports = new Map<Pivot, Inspection>()
  readonly #book: WorkbookReader
  #running:
    { readonly pivot: Pivot; readonly r: number; readonly c: number; readonly rows: readonly RowKey[] } | undefined
  constructor(book: WorkbookReader) {
    this.#book = book
  }
  members(sheet: SheetReader, row: number, column: number): PivotMembers | Refusal | undefined {
    for (const pivot of sheet.parts.pivots ?? []) {
      const box = boxIn(sheet, pivot.area)
      if (
        box === undefined ||
        row <= box.fromRow ||
        row > box.toRow ||
        column <= box.fromColumn ||
        column > box.toColumn
      )
        continue
      const inspected = this.#reports.get(pivot) ?? inspect(this.#book, sheet, pivot)
      this.#reports.set(pivot, inspected)
      const { report, info } = inspected,
        source = this.#book.sheet(pivot.source)
      const across = report === undefined ? undefined : report.across?.[column - box.fromColumn - report.labels]
      const inputs =
        pivot.expression === undefined
          ? [valuesOf(pivot)[across?.value ?? 0]?.column ?? pivot.values]
          : fieldsOfMeasure(pivot.expression)
      const columns = inputs.map((key) => source?.columns.positionOf(key)).filter((n) => n !== undefined),
        field = columns[0]
      if (report === undefined || source === undefined || field === undefined)
        return refuse('unconfirmed', `Refresh the pivot at ${info.at} before tracing source rows`)
      const r = row - box.fromRow - report.headings,
        c = column - box.fromColumn - report.labels,
        line = report.sources[r],
        totals = report.sources.at(-1),
        grand = (pivot.moreValues?.length ?? 0) - (across?.value ?? 0) + 1
      if (r < 0 || c < 0) continue
      let rows = line?.[c]
      if (info.showAs === 'shareOfRow') rows = line?.at(-grand)
      if (info.showAs === 'shareOfColumn' || info.showAs === 'rank')
        rows = info.showAs === 'rank' && line === totals ? [] : totals?.[c]
      if (info.showAs === 'shareOfTotal') rows = totals?.at(-grand)
      if (info.showAs === 'runningTotal' && line !== undefined && c < line.length - 1) {
        if (this.#running?.pivot !== pivot || this.#running.r !== r || this.#running.c !== c)
          this.#running = { pivot, r, c, rows: line.slice(0, c + 1).flat() }
        rows = this.#running.rows
      }
      return { source, column: field, columns, info, rows: rows ?? [] }
    }
    return undefined
  }
}
