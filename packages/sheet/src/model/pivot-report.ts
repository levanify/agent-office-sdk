import { refuse, type Refusal } from '@office/core'
import { calendarOf, lower } from '@office/draw'
import { shownValue, type Scalar } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { Pivot, Table } from './sheet-parts.ts'
import { evaluateMeasure, fieldsOfMeasure } from './pivot-expression.ts'
import { projected, measureTitles, PivotSum } from './pivot-measures.ts'
import { tableBox } from './table-area.ts'
import type { SheetReader } from './workbook.ts'

interface TableHere {
  readonly table: Table
  readonly sheet: SheetReader
}

type Label = number | string | boolean | null
type Measure = Pivot['aggregate']
export interface PivotReport {
  readonly ambiguousBlank: boolean
  readonly cells: readonly (readonly Scalar[])[]
  readonly sources: readonly (readonly (readonly RowKey[])[])[]
}
const mostOutput = 10_000,
  mostInput = 100_000
const key = (label: Label): Label => (typeof label === 'string' ? lower(label) : label)
const labelOf = (label: Label): Label => label ?? '(blank)'
const rank = (v: Label): number => (v === null ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2)
function compare(a: Label, b: Label): number {
  const byKind = rank(a) - rank(b)
  if (byKind !== 0) return byKind
  const first = key(a),
    second = key(b)
  return first === null || second === null || first === second ? 0 : first < second ? -1 : 1
}

class Group {
  readonly #rows: RowKey[] = []
  #parts?: Map<ColumnKey, Group>
  addFields(row: RowKey, fields: ReadonlyMap<ColumnKey, Scalar>): void {
    this.#rows.push(row)
    this.#parts ??= new Map()
    for (const [field, value] of fields) {
      const group = this.#parts.get(field) ?? new Group()
      group.include(value)
      this.#parts.set(field, group)
    }
  }
  subtotal(field: ColumnKey, aggregate: Measure): Scalar {
    return this.#parts?.get(field)?.value(aggregate) ?? null
  }
  get rows(): readonly RowKey[] {
    return this.#rows
  }
  #count = 0
  #filled = 0
  readonly #sum = new PivotSum()
  #min = Infinity
  #max = -Infinity
  #error: Scalar = null
  add(row: RowKey, value: Scalar): void {
    this.#rows.push(row)
    this.include(value)
  }
  include(value: Scalar): void {
    if (value !== null) this.#filled++
    if (typeof value === 'object' && value !== null) this.#error ??= value
    if (typeof value !== 'number') return
    this.#count++
    this.#sum.include(value)
    this.#min = Math.min(this.#min, value)
    this.#max = Math.max(this.#max, value)
  }
  value(aggregate: Measure): Scalar {
    if (aggregate === 'count') return this.#filled
    if (this.#error !== null) return this.#error
    if (this.#count === 0) return null
    if (aggregate === 'min') return this.#min
    if (aggregate === 'max') return this.#max
    const total = this.#sum.total
    return Number.isFinite(total) ? (aggregate === 'sum' ? total : total / this.#count) : { error: '#NUM!' }
  }
}

export function groupedDate(value: Label, bucket: Pivot['rowDates'], date1904: boolean): Label | undefined {
  if (value === null || bucket === undefined || bucket === 'none') return value
  if (typeof value !== 'number' || value < 0 || !Number.isFinite(value)) return undefined
  const { year, month } = calendarOf(value, date1904)
  if (year > 9999) return undefined
  return bucket === 'year'
    ? year
    : bucket === 'quarter'
      ? `${year} Q${Math.ceil(month / 3)}`
      : `${year}-${String(month).padStart(2, '0')}`
}
type Axis = Label | symbol
export function pivotReport(
  { table, sheet }: TableHere,
  definition: Pick<
    Pivot,
    | 'rows'
    | 'columns'
    | 'values'
    | 'aggregate'
    | 'rowDates'
    | 'columnDates'
    | 'rowOrder'
    | 'showAs'
    | 'filter'
    | 'dateWindow'
    | 'expression'
  >,
  date1904: boolean,
): PivotReport | Refusal<'deleted' | 'invalid' | 'too_large' | 'unconfirmed'> {
  const source = tableBox(sheet, table),
    { rows, columns, values, aggregate } = definition
  const title = (column: ColumnKey) => table.columns.find((field) => field.column === column)?.name
  const heading = title(rows),
    topName = title(columns),
    measure = title(values)
  if (source === undefined || heading === undefined || topName === undefined || measure === undefined)
    return refuse('deleted', 'A pivot field was removed. Select its replacement by name')
  if (source.lastData - source.firstData + 1 > mostInput)
    return refuse('too_large', 'Use at most 100,000 pivot input rows')
  if (definition.showAs === 'runningTotal' && aggregate !== 'sum' && aggregate !== 'count')
    return refuse('invalid', 'Use a sum or count for a running total')
  const expression = definition.expression
  const dependencies = expression === undefined ? [values] : fieldsOfMeasure(expression)
  if (dependencies.length * (source.lastData - source.firstData + 1) > 500_000)
    return refuse('too_large', 'Use at most 500,000 source cells per calculation')
  if (dependencies.some((field) => title(field) === undefined))
    return refuse('deleted', 'Select a replacement for a removed calculation field')
  if (expression !== undefined && definition.showAs === 'runningTotal' && expression.scope === 'group')
    return refuse('invalid', 'Choose a row calculation before requesting a running total')
  const grouped = expression?.scope === 'group' ? expression : undefined
  const result = (group: Group | undefined): Scalar =>
    group === undefined
      ? null
      : grouped === undefined
        ? group.value(aggregate)
        : evaluateMeasure(grouped, (field) => group.subtotal(field, aggregate))
  const dates = definition.dateWindow
  if (dates !== undefined && title(dates.column) === undefined)
    return refuse('deleted', 'Choose a replacement for the removed date field')
  const filter = definition.filter,
    included = new Set(filter?.members.map(key))
  if (filter !== undefined && title(filter.column) === undefined)
    return refuse('deleted', 'Choose a replacement for the removed pivot filter field')
  const signature = JSON.stringify([
    table.id,
    table.area,
    table.headings,
    table.totals,
    heading,
    topName,
    measure,
    rows,
    columns,
    values,
    aggregate,
    definition.rowDates,
    definition.columnDates,
    definition.rowOrder,
    definition.showAs,
    filter,
    dates,
    expression,
    date1904,
  ])
  const reused = sheet.recentPivots?.read(sheet, signature)
  if (reused !== undefined) return reused
  const grand = Symbol('total')
  const left = new Map<Label, Label>(),
    top = new Map<Label, Label>(),
    grid = new Map<Axis, Map<Axis, Group>>()
  for (let index = source.firstData; index <= source.lastData; index++) {
    const row = sheet.rows.keyAt(index)
    if (row === undefined) return refuse('deleted', 'A source row was deleted')
    const at = (column: ColumnKey) => sheet.cell(row, column)
    if (filter !== undefined) {
      const cell = at(filter.column),
        value = shownValue(cell)
      if (cell?.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved')
        return refuse('unconfirmed', 'Recalculate the pivot filter field before refreshing')
      if ((typeof value === 'object' && value !== null) || !included.has(key(value))) continue
    }
    if (dates !== undefined) {
      const cell = at(dates.column),
        serial = shownValue(cell)
      if (cell?.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved')
        return refuse('unconfirmed', 'Recalculate the date field before refreshing')
      if (serial === null) continue
      if (typeof serial !== 'number' || serial < 0 || serial >= 2_958_466)
        return refuse('invalid', 'The date field must contain only Excel dates or blanks')
      const { year, month, day } = calendarOf(serial, date1904)
      if (year > 9999) return refuse('invalid', 'The date field contains a value after the last Excel date')
      const iso = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
      if (iso < dates.from || iso > dates.through) continue
    }
    const x = at(rows),
      y = at(columns),
      inputs = dependencies.map(at)
    if (
      [x, y, ...inputs].some(
        (cell) => cell?.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved',
      )
    )
      return refuse('unconfirmed', 'Recalculate or confirm the pivot source before refreshing')
    const leftValue = shownValue(x),
      topValue = shownValue(y)
    const fields =
      expression === undefined ? undefined : new Map(dependencies.map((column, i) => [column, shownValue(inputs[i])]))
    const amountValue =
      expression?.scope === 'row'
        ? evaluateMeasure(expression, (field) => fields?.get(field) ?? null)
        : shownValue(inputs[0])
    if ((leftValue !== null && typeof leftValue === 'object') || (topValue !== null && typeof topValue === 'object'))
      return refuse('invalid', 'Fix error values in the pivot row and column fields')
    const a = groupedDate(leftValue, definition.rowDates, date1904),
      b = groupedDate(topValue, definition.columnDates, date1904)
    if (a === undefined || b === undefined)
      return refuse('invalid', 'Group dates only in fields containing Excel date numbers or blanks')
    const r = key(a),
      c = key(b)
    if (!left.has(r)) left.set(r, a)
    if (!top.has(c)) top.set(c, b)
    if ((left.size + 3) * (top.size + 2) > mostOutput)
      return refuse('too_large', 'Use at most 10,000 pivot output cells')
    for (const across of [r, grand] as const) {
      const line = grid.get(across) ?? new Map<Axis, Group>()
      grid.set(across, line)
      for (const down of [c, grand] as const) {
        const group = line.get(down) ?? new Group()
        if (grouped !== undefined && fields !== undefined) group.addFields(row, fields)
        else group.add(row, amountValue)
        line.set(down, group)
      }
    }
  }
  const order = (a: Label, b: Label): number => {
    if (definition.rowOrder === undefined || definition.rowOrder === 'label') return compare(a, b)
    const x = result(grid.get(key(a))?.get(grand)),
      y = result(grid.get(key(b))?.get(grand))
    if (typeof x !== 'number') return typeof y === 'number' ? 1 : compare(a, b)
    if (typeof y !== 'number') return -1
    return x === y ? compare(a, b) : definition.rowOrder === 'largest' ? y - x : x - y
  }
  const labels = [...left.values()].sort(order),
    headers = [...top.values()].sort(compare)
  const prefix = definition.showAs === undefined ? '' : measureTitles[definition.showAs] + ' · '
  const lines: Scalar[][] = [],
    names: Scalar[] = []
  const cells: Scalar[][] = [
      [prefix + (expression?.name ?? `${aggregate} of ${measure}`), topName, ...headers.map(() => null)],
      [heading, ...headers.map(labelOf), 'Grand Total'],
    ],
    sources: (readonly RowKey[])[][] = []
  for (const label of [...labels, grand] as const) {
    const line = grid.get(label === grand ? grand : key(label))
    const groups = [...headers.map((column) => line?.get(key(column))), line?.get(grand)]
    names.push(label === grand ? 'Grand Total' : labelOf(label))
    lines.push(groups.map(result))
    sources.push(groups.map((group) => group?.rows ?? []))
  }
  for (const [index, line] of projected(lines, definition.showAs).entries()) cells.push([names[index] ?? null, ...line])
  const report = {
    cells,
    sources,
    ambiguousBlank: [left, top].some((labels) => labels.has(null) && labels.has('(blank)')),
  }
  sheet.recentPivots?.keep(
    sheet,
    signature,
    [
      rows,
      columns,
      ...dependencies,
      ...(filter === undefined ? [] : [filter.column]),
      ...(dates === undefined ? [] : [dates.column]),
    ],
    report,
  )
  return report
}
