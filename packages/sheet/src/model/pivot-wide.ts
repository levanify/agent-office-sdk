import { nameOfValue, rowFieldsOf, valuesOf } from './pivot-fields.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { shownValue, type Scalar } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import {
  compare,
  Group,
  groupedDate,
  key,
  type Label,
  labelOf,
  mostInput,
  mostOutput,
  type PivotAcross,
  type PivotLine,
  type PivotReport,
  type TableHere,
} from './pivot-group.ts'
import { rowsChosen } from './pivot-selection.ts'
import type { Pivot } from './sheet-parts.ts'
import { tableBox } from './table-area.ts'

type Definition = Omit<Pivot, 'area' | 'source' | 'table'>
type Problem = Refusal<'deleted' | 'invalid' | 'too_large' | 'unconfirmed'>

const everything = undefined
class Node {
  readonly label: Label
  readonly parts = new Map<Label, Node>()
  readonly #totals = new Map<Label | undefined, readonly Group[]>()
  constructor(label: Label) {
    this.label = label
  }
  readonly under = (label: Label): Node => {
    const known = this.parts.get(key(label)) ?? new Node(label)
    this.parts.set(key(label), known)
    return known
  }
  readonly add = (at: Label | undefined, row: RowKey, values: readonly Scalar[]): void => {
    const groups = this.#totals.get(at) ?? values.map(() => new Group())
    this.#totals.set(at, groups)
    for (const [i, value] of values.entries()) groups[i]?.add(row, value)
  }
  readonly at = (across: Label | undefined, value: number): Group | undefined => this.#totals.get(across)?.[value]
}

interface Counted {
  readonly root: Node
  readonly top: ReadonlyMap<Label, Label>
}
function countedRows(here: TableHere, definition: Definition, date1904: boolean): Counted | Problem {
  const { table, sheet } = here,
    source = tableBox(sheet, table),
    fields = rowFieldsOf(definition),
    values = valuesOf(definition),
    { columns } = definition,
    known = (column: ColumnKey): boolean => table.columns.some((field) => field.column === column)
  if (
    source === undefined ||
    ![...fields, ...values.map((v) => v.column), ...(columns === undefined ? [] : [columns])].every(known)
  )
    return refuse('deleted', 'A pivot field was removed. Select its replacement by name')
  const count = source.lastData - source.firstData + 1
  if (count > mostInput || count * values.length > 500_000)
    return refuse('too_large', 'Use at most 100,000 pivot input rows and 500,000 source cells')
  const chosen = rowsChosen(here, definition, date1904)
  if (isRefusal(chosen)) return chosen
  const root = new Node(null),
    top = new Map<Label, Label>(),
    paths = new Set<Node>()
  for (let index = source.firstData; index <= source.lastData; index++) {
    const row = sheet.rows.keyAt(index)
    if (row === undefined) return refuse('deleted', 'A source row was deleted')
    const kept = chosen.keeps(row)
    if (isRefusal(kept)) return kept
    if (!kept) continue
    const read = [...fields, ...(columns === undefined ? [] : [columns]), ...values.map((v) => v.column)].map((c) =>
      sheet.cell(row, c),
    )
    if (
      read.some(
        (cell) => cell?.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved',
      )
    )
      return refuse('unconfirmed', 'Recalculate or confirm the pivot source before refreshing')
    const labels: Label[] = []
    for (const [i, cell] of read.slice(0, read.length - values.length).entries()) {
      const value = shownValue(cell)
      if (typeof value === 'object' && value !== null)
        return refuse('invalid', 'Fix error values in the pivot row and column fields')
      const label = groupedDate(
        value,
        i === 0 ? definition.rowDates : i === fields.length ? definition.columnDates : undefined,
        date1904,
      )
      if (label === undefined)
        return refuse('invalid', 'Group dates only in fields containing Excel date numbers or blanks')
      labels.push(label)
    }
    const across = columns === undefined ? undefined : (labels.at(-1) ?? null),
      amounts = read.slice(read.length - values.length).map((cell) => shownValue(cell))
    if (across !== undefined && !top.has(key(across))) top.set(key(across), across)
    let node = root
    for (const level of [undefined, ...labels.slice(0, fields.length)]) {
      if (level !== undefined) node = node.under(level)
      node.add(everything, row, amounts)
      if (across !== undefined) node.add(key(across), row, amounts)
    }
    paths.add(node)
    if ((paths.size + 3) * (top.size + 2) * values.length > mostOutput)
      return refuse('too_large', 'Use at most 10,000 pivot output cells')
  }
  return { root, top }
}

interface Line extends PivotLine {
  readonly node: Node
  readonly labels: readonly Scalar[]
}
function linesOf(
  root: Node,
  depth: number,
  compact: boolean,
  sorted: (node: Node) => readonly Node[],
): readonly Line[] {
  const lines: Line[] = [],
    blanks = (count: number): readonly Scalar[] => Array.from({ length: count }, () => null)
  const walk = (node: Node, path: readonly Label[], first: readonly Scalar[]): void => {
    for (const [i, child] of sorted(node).entries()) {
      const here = [...path, child.label],
        name = labelOf(child.label),
        before = i === 0 ? first : blanks(path.length),
        leaf = here.length === depth
      if (compact) {
        lines.push({ kind: leaf ? 'item' : 'group', path: here, node: child, labels: [name] })
        if (!leaf) walk(child, here, [])
        continue
      }
      if (leaf) {
        lines.push({ kind: 'item', path: here, node: child, labels: [...before, name] })
        continue
      }
      walk(child, here, [...before, name])
      lines.push({
        kind: 'subtotal',
        path: here,
        node: child,
        labels: [...blanks(path.length), `${String(name)} Total`, ...blanks(depth - here.length)],
      })
    }
  }
  walk(root, [], [])
  lines.push({ kind: 'grand', path: [], node: root, labels: ['Grand Total', ...blanks(compact ? 0 : depth - 1)] })
  return lines
}
function share(value: Scalar, base: Scalar): Scalar {
  if (typeof value !== 'number') return value
  if (typeof base !== 'number') return base ?? { error: '#DIV/0!' }
  return base === 0 ? { error: '#DIV/0!' } : value / base
}

export function wideReport(here: TableHere, definition: Definition, date1904: boolean): PivotReport | Problem {
  const { showAs = 'value', expression } = definition
  if (expression !== undefined || showAs === 'rank' || showAs === 'runningTotal')
    return refuse(
      'invalid',
      'A rank, a running total and an expression need one row field, one column field and one value, without a layout',
    )
  const known = here.sheet.recentPivots,
    signature = JSON.stringify(['wide', here.table, definition, date1904]),
    reused = known?.read(here.sheet, signature)
  if (reused !== undefined) return reused
  const found = countedRows(here, definition, date1904)
  if (isRefusal(found)) return found
  const { root, top } = found,
    fields = rowFieldsOf(definition),
    values = valuesOf(definition),
    title = (column: ColumnKey): string | undefined => here.table.columns.find((c) => c.column === column)?.name,
    names = values.map((value) => nameOfValue(value, title)),
    compact = definition.layout === 'compact',
    labels = compact ? 1 : fields.length,
    heads = compact && fields.length > 1 ? ['Row Labels'] : fields.map((f) => title(f) ?? '')
  const amount = (node: Node, across: Label | undefined, value: number): Scalar => {
    const spec = values[value]
    return spec === undefined ? null : (node.at(across, value)?.value(spec.aggregate) ?? null)
  }
  const order = (a: Node, b: Node): number => {
    const { rowOrder } = definition
    if (rowOrder === undefined || rowOrder === 'label') return compare(a.label, b.label)
    const x = amount(a, everything, 0),
      y = amount(b, everything, 0)
    if (typeof x !== 'number') return typeof y === 'number' ? 1 : compare(a.label, b.label)
    if (typeof y !== 'number') return -1
    return x === y ? compare(a.label, b.label) : rowOrder === 'largest' ? y - x : x - y
  }
  const lines = linesOf(root, fields.length, compact, (node) => [...node.parts.values()].sort(order)),
    tops = [...top.values()].sort(compare),
    keys: readonly (Label | undefined)[] = [...tops.map(key), everything],
    across: readonly PivotAcross[] = [...tops, undefined].flatMap((label) =>
      values.map((_, value) => ({ label, value })),
    ),
    blank = (count: number): readonly Scalar[] => Array.from({ length: count }, () => null),
    topName = definition.columns === undefined ? undefined : (title(definition.columns) ?? '')
  const headings: (readonly Scalar[])[] =
    topName === undefined
      ? [[...heads, ...names]]
      : values.length === 1
        ? [
            [names[0] ?? null, ...blank(labels - 1), topName, ...blank(tops.length)],
            [...heads, ...tops.map(labelOf), 'Grand Total'],
          ]
        : [
            [...blank(labels), topName, ...blank(across.length - 1)],
            [
              ...blank(labels),
              ...tops.flatMap((label) => [labelOf(label), ...blank(values.length - 1)]),
              ...names.map((name) => `Total ${name}`),
            ],
            [...heads, ...tops.flatMap(() => names), ...blank(values.length)],
          ]
  const shown = (node: Node, column: Label | undefined, value: number): Scalar => {
    const own = amount(node, column, value)
    return showAs === 'value'
      ? own
      : share(
          own,
          amount(showAs === 'shareOfRow' ? node : root, showAs === 'shareOfColumn' ? column : everything, value),
        )
  }
  const report: PivotReport = {
    cells: [
      ...headings,
      ...lines.map((line) => [
        ...line.labels,
        ...keys.flatMap((column) => values.map((_, value) => shown(line.node, column, value))),
      ]),
    ],
    sources: lines.map((line) =>
      keys.flatMap((column) => values.map((_, value) => line.node.at(column, value)?.rows ?? [])),
    ),
    headings: headings.length,
    labels,
    lines: lines.map(({ kind, path }) => ({ kind, path })),
    across,
    ambiguousBlank: ambiguous(root) || (top.has(null) && top.has('(blank)')),
  }
  known?.keep(
    here.sheet,
    signature,
    [
      ...fields,
      ...(definition.columns === undefined ? [] : [definition.columns]),
      ...values.map((v) => v.column),
      ...(definition.filter === undefined ? [] : [definition.filter.column]),
      ...(definition.dateWindow === undefined ? [] : [definition.dateWindow.column]),
    ],
    report,
  )
  return report
}
const ambiguous = (node: Node): boolean =>
  (node.parts.has(null) && node.parts.has('(blank)')) || [...node.parts.values()].some(ambiguous)
