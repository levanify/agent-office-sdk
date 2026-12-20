import { isRefusal, refuse, type Refusal } from '@office/core'
import { plan, type Column } from '../model/calculations.ts'
import type { ContactValue } from '../model/contact.ts'
import { recordId, tableId, type BaseReader } from '../model/records.ts'
import { related } from './related.ts'

type Cell = { readonly id: string; readonly kind: 'count' | 'duration'; readonly value: number } |
  { readonly id: string; readonly kind: 'lookup'; readonly fieldKind: ContactValue['kind']; readonly value: readonly ContactValue['value'][] }
const missing = () => refuse('deleted', 'Choose a valid record and linked column')
const denied = () => refuse('not_allowed', 'Choose granted records and calculated inputs')

function compute(base: BaseReader, row: string, column: Column, values: ReadonlyMap<string, Cell>): Cell | Refusal {
  const { id } = column
  if ('relation' in column) {
    const link = base.relations.get(column.relation), key = recordId.safeParse(row)
    if (link === undefined || !key.success) return missing()
    if (column.kind === 'count') return { id, kind: 'count', value: link.forward.get(key.data)?.length ?? 0 }
    const result = related(base, column.relation, row, column.field)
    if (isRefusal(result)) return result
    if (column.kind === 'sum') return result.seconds === undefined ? missing() : { id, kind: 'duration', value: result.seconds }
    const field = base.tables.get(link.spec.targetTable)?.definition.fields.find(f => f.id === column.field)
    return field === undefined ? missing() : { id, kind: 'lookup', fieldKind: field.kind, value: result.values }
  }
  const left = values.get(column.kind === 'add' ? column.left : column.source)
  if (left === undefined || left.kind === 'lookup') return missing()
  const right = column.kind === 'add' ? values.get(column.right)?.value : column.factor
  if (typeof right !== 'number') return missing()
  const value = column.kind === 'add' ? left.value + right : left.value * right
  return Number.isSafeInteger(value) ? { id, kind: left.kind, value } : refuse('invalid', 'Reduce the calculated total to a safe whole number')
}

export function calculated(base: BaseReader | undefined, table: string, record: string, allowed?: readonly string[]) {
  const key = tableId.safeParse(table), row = recordId.safeParse(record)
  if (base === undefined || !key.success || !row.success || !base.tables.get(key.data)?.rows.has(row.data)) {
    return allowed === undefined ? missing() : denied()
  }
  const all = base.calculations.get(key.data) ?? []
  const selected = allowed === undefined ? all : all.filter(c => allowed.includes(c.id))
  if (allowed !== undefined && (allowed.length === 0 || allowed.length !== selected.length)) return denied()
  const sequence = plan(base, table, selected)
  if (isRefusal(sequence)) return allowed === undefined ? sequence : denied()
  const values = new Map<string, Cell>()
  for (const column of sequence) {
    const cell = compute(base, row.data, column, values)
    if (isRefusal(cell)) return cell
    values.set(column.id, cell)
  }
  return selected.map(column => {
    const result = values.get(column.id)
    if (result === undefined) throw new Error('Missing calculated column')
    return result
  })
}
