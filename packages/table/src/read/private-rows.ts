import {
  recordGroup,
  isRefusal,
  type RecordGroup,
  type DurationUnit,
  type Subtotal,
  type Refusal,
  recordFilter,
  recordRules,
  type RecordRules,
  type RecordHighlight,
  refuse,
  type RecordOrder,
  type RecordFilter,
} from '@office/core'
import type { TableReader } from '../model/records.ts'
import { compile, groupRows, type Group, type RecordView, query, type Predicate } from './query.ts'

function combine(mode: RecordFilter['mode'], clauses: readonly Predicate[]): Predicate {
  return mode === 'all' ? { all: clauses } : { any: clauses }
}
function predicate({ mode, clauses }: RecordFilter) {
  return combine(
    mode,
    clauses.map((term) => ('field' in term ? term : combine(term.mode, term.clauses))),
  )
}
export function visibleRule({ clauses }: RecordFilter, columns: readonly string[]) {
  return clauses.every((term) =>
    'field' in term ? columns.includes(term.field) : term.clauses.every(({ field }) => columns.includes(field)),
  )
}
function matching(table: TableReader, order?: RecordOrder, filter?: RecordFilter) {
  if (filter === undefined) return query(table, { order })
  const parsed = recordFilter.safeParse(filter)
  if (!parsed.success) return refuse('invalid', 'Choose at least one typed condition for each filter group')
  return query(table, { order, where: predicate(parsed.data) })
}

function highlighted(
  table: TableReader,
  rows: readonly RecordView[],
  columns: readonly string[] | undefined,
  rules: RecordRules | undefined,
): readonly ProjectedRow[] | Refusal {
  if (rules === undefined) return rows
  const parsed = recordRules.safeParse(rules)
  if (!parsed.success) return refuse('invalid', 'Choose up to 64 colors and conditions')
  const checks: { readonly matches: (row: RecordView) => boolean; readonly highlight: RecordHighlight }[] = []
  for (const { when, color } of parsed.data) {
    if (columns !== undefined && !visibleRule(when, columns))
      return refuse('invalid', 'Highlight rows using visible fields')
    const matches = compile(table, predicate(when), 0)
    if (isRefusal(matches)) return matches
    checks.push({ matches, highlight: { color, priority: checks.length + 1 } })
  }
  return rows.map((row) => {
    const found = checks.find((check) => check.matches(row))
    return found === undefined ? row : { ...row, highlight: found.highlight }
  })
}

export interface ProjectedRow extends RecordView {
  readonly highlight?: RecordHighlight
  readonly groups?: readonly Subtotal[]
}
export function elapsed(seconds: number, unit: DurationUnit) {
  if (unit === 'seconds') return String(seconds) + ' s'
  const hours = Math.floor(seconds / 3600)
  const pad = (n: number) => String(n).padStart(2, '0')
  const clock =
    (unit === 'days' ? pad(hours % 24) : String(hours)) +
    ':' +
    pad(Math.floor(seconds / 60) % 60) +
    ':' +
    pad(seconds % 60)
  return unit === 'days' ? String(Math.floor(hours / 24)) + 'd ' + clock : clock
}

export function privateRows(
  table: TableReader,
  order?: RecordOrder,
  filter?: RecordFilter,
  group?: RecordGroup,
  columns?: readonly string[],
  rules?: RecordRules,
): readonly ProjectedRow[] | Refusal {
  const selected = matching(table, order, filter)
  if (isRefusal(selected)) return selected
  const rows = highlighted(table, selected, columns, rules)
  if (isRefusal(rows) || group === undefined) return rows
  const parsed = recordGroup.safeParse(group)
  if (!parsed.success) return refuse('invalid', 'Supply one or more dimensions and an optional elapsed field')
  const { dimensions, duration, unit } = parsed.data
  if (unit !== undefined && duration === undefined) return refuse('invalid', 'Choose a duration to display units')
  if (
    columns !== undefined &&
    (dimensions.some((id) => !columns.includes(id)) || (duration !== undefined && !columns.includes(duration)))
  )
    return refuse('invalid', 'Group and total only visible columns')
  const grouped = groupRows(table, rows, dimensions, duration)
  if (isRefusal(grouped)) return grouped
  const members = new Map(rows.map((row) => [row.id, row]))
  const output: ProjectedRow[] = []
  function visit(buckets: readonly Group[], parents: readonly Subtotal[]) {
    const field = dimensions[parents.length]
    if (field === undefined) throw Error('Missing group dimension')
    for (const bucket of buckets) {
      const { key, ids, seconds, children } = bucket
      const total = duration === undefined ? {} : { seconds, elapsed: elapsed(seconds, unit ?? 'hours') }
      const path = [...parents, { field, key, count: ids.length, ...total }]
      if (children.length !== 0) visit(children, path)
      else
        for (const id of ids) {
          const member = members.get(id)
          if (member === undefined) throw Error('Missing group member')
          output.push({ ...member, groups: path })
        }
    }
  }
  visit(grouped, [])
  return output
}
