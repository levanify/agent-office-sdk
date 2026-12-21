import { isRefusal, record, refuse } from '@office/core'
import { z } from 'zod'
import { fieldId } from '../model/contact.ts'
import type { TableReader } from '../model/records.ts'
import { groupRows, query } from './query.ts'

const columns = record({ group: fieldId, order: fieldId, measure: fieldId.nullable(), fields: z.array(fieldId).min(1).max(64).readonly() })
const condition = record({ field: fieldId, equals: z.union([z.string(), z.number(), z.boolean(), z.null()]) })
export type CardColumns = z.input<typeof columns>
export type CardFilter = z.input<typeof condition>
const denied = () => refuse('not_allowed', 'Choose visible card fields')

export function cards(table: TableReader, revision: number, input: CardColumns, filter?: CardFilter) {
  const spec = columns.safeParse(input), predicate = condition.optional().safeParse(filter)
  const invalid = () => refuse('invalid', 'Choose a single choice status, decimal rank, optional duration and distinct card columns')
  if (!spec.success || !predicate.success) return invalid()
  const { group, order, measure, fields } = spec.data
  if (new Set(fields).size !== fields.length) return invalid()
  if (predicate.data !== undefined && !fields.includes(predicate.data.field)) return denied()
  const indexes = new Map(table.definition.fields.map((field, index) => [field.id, index]))
  const status = table.definition.fields.find(f => f.id === group), rank = table.definition.fields.find(f => f.id === order)
  if (status === undefined || rank === undefined || (measure !== null && !indexes.has(measure))) return denied()
  if (status.kind !== 'choice' || status.multiple || rank.kind !== 'decimal') return invalid()
  const selected: number[] = []
  for (const id of fields) {
    const index = indexes.get(id)
    if (index === undefined) return denied()
    selected.push(index)
  }
  const rows = query(table, { order: [{ field: order, direction: 'asc' }], ...(predicate.data === undefined ? {} : { where: predicate.data }) })
  if (isRefusal(rows)) return rows
  const groups = groupRows(table, rows, [group], measure ?? undefined)
  if (isRefusal(groups)) return groups
  return {
    revision,
    rows: rows.map(row => ({
      id: row.id,
      cells: selected.map(index => {
        const cell = row.cells[index]
        if (cell === undefined) throw new Error('Missing checked card column')
        const { field, kind, display, value } = cell
        return { field, kind, display, value }
      }),
    })),
    groups: groups.map(({ key, seconds, ids }) => ({ key, seconds, ids, count: ids.length })),
  }
}
