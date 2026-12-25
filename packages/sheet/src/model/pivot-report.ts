import {
  type TableHere,
  type Label,
  type PivotReport,
  mostOutput,
  mostInput,
  key,
  labelOf,
  compare,
  Group,
  groupedDate,
  type Axis,
} from './pivot-group.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { shownValue, type Scalar } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { Pivot } from './sheet-parts.ts'
import { evaluateMeasure, fieldsOfMeasure } from './pivot-expression.ts'
import { projected, measureTitles } from './pivot-measures.ts'
import { rowsChosen } from './pivot-selection.ts'
import { wideReport } from './pivot-wide.ts'
import { isWide } from './pivot-fields.ts'
import { tableBox } from './table-area.ts'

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
    | 'moreRows'
    | 'moreValues'
    | 'valueName'
    | 'layout'
  >,
  date1904: boolean,
): PivotReport | Refusal<'deleted' | 'invalid' | 'too_large' | 'unconfirmed'> {
  const source = tableBox(sheet, table),
    { rows, columns, values, aggregate } = definition
  if (columns === undefined || isWide(definition)) return wideReport({ table, sheet }, definition, date1904)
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
  const chosen = rowsChosen({ table, sheet }, definition, date1904)
  if (isRefusal(chosen)) return chosen
  const { filter, dates } = chosen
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
    definition.valueName,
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
    const at = (column: ColumnKey) => sheet.cell(row, column),
      kept = chosen.keeps(row)
    if (isRefusal(kept)) return kept
    if (!kept) continue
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
      [
        prefix + (expression?.name ?? definition.valueName ?? `${aggregate} of ${measure}`),
        topName,
        ...headers.map(() => null),
      ],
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
    headings: 2,
    labels: 1,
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
