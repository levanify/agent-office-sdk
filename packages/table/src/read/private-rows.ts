import { recordFilter, refuse, type RecordOrder, type RecordFilter } from '@office/core'
import type { TableReader } from '../model/records.ts'
import { query, type Predicate } from './query.ts'

function combine(mode: RecordFilter['mode'], clauses: readonly Predicate[]): Predicate {
  return mode === 'all' ? { all: clauses } : { any: clauses }
}
export function privateRows(table: TableReader, order?: RecordOrder, filter?: RecordFilter) {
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
