import {
  recordGroup,
  isRefusal,
  type RecordGroup,
  type DurationUnit,
  type Subtotal,
  type Refusal,
  recordFilter,
  refuse,
  type RecordOrder,
  type RecordFilter,
} from '@office/core'
import type { TableReader } from '../model/records.ts'
import { groupRows, type Group, type RecordView, query, type Predicate } from './query.ts'

function combine(mode: RecordFilter['mode'], clauses: readonly Predicate[]): Predicate {
  return mode === 'all' ? { all: clauses } : { any: clauses }
}
function matching(table: TableReader, order?: RecordOrder, filter?: RecordFilter) {
  if (filter === undefined) return query(table, { order })
  const parsed = recordFilter.safeParse(filter)
  if (!parsed.success) return refuse('invalid', 'Choose at least one typed condition for each filter group')
  const { mode, clauses } = parsed.data
  return query(table, {
    order,
    where: combine(
      mode,
      clauses.map((term) => ('field' in term ? term : combine(term.mode, term.clauses))),
    ),
  })
}

export interface ProjectedRow extends RecordView {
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
): readonly ProjectedRow[] | Refusal {
  const rows = matching(table, order, filter)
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
