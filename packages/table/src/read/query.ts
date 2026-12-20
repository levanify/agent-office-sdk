import { isRefusal, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import type { ContactValue } from '../model/contact.ts'
import { ordered, type TableReader } from '../model/records.ts'
import { compareDecimal } from '../model/scalar.ts'

type Value = ContactValue['value']
export type Predicate =
  | { readonly field: string; readonly equals: Value }
  | { readonly all: readonly Predicate[] }
  | { readonly any: readonly Predicate[] }
export interface Query {
  readonly where?: Predicate
  readonly order?: readonly { readonly field: string; readonly direction: 'asc' | 'desc' }[]
}
export interface RecordView { readonly id: string; readonly cells: readonly ContactValue[] }
export interface Group { readonly key: Value; readonly ids: readonly string[]; readonly seconds: number; readonly children: readonly Group[] }

const rule = z.union([
  record({ field: z.string(), equals: z.union([z.string(), z.number(), z.boolean(), z.null()]) }),
  record({ all: listOf(z.unknown()) }), record({ any: listOf(z.unknown()) }),
])
const request = record({ where: z.unknown().optional(), order: listOf(record({ field: z.string(), direction: z.enum(['asc', 'desc']) })).optional() })
const invalid = () => refuse('invalid', 'Use known fields, distinct sort keys and comparisons matching each field kind')

type Matches = (row: RecordView) => boolean
export function compile(table: TableReader, input: unknown, depth: number): Matches | Refusal {
  if (depth > 32) return invalid()
  const parsed = rule.safeParse(input)
  if (!parsed.success) return invalid()
  const condition = parsed.data
  if ('field' in condition) {
    const index = table.definition.fields.findIndex(f => f.id === condition.field)
    const field = table.definition.fields[index]
    if (field === undefined) return invalid()
    const type = field.kind === 'flag' ? 'boolean' : field.kind === 'duration' || field.kind === 'rating' ? 'number' : 'string'
    if (condition.equals !== null && typeof condition.equals !== type) return invalid()
    return row => row.cells[index]?.value === condition.equals
  }
  const children: Matches[] = []
  for (const child of 'all' in condition ? condition.all : condition.any) {
    const matches = compile(table, child, depth + 1)
    if (isRefusal(matches)) return matches
    children.push(matches)
  }
  return 'all' in condition ? row => children.every(matches => matches(row)) : row => children.some(matches => matches(row))
}

function compare(a: ContactValue, b: ContactValue, direction: number) {
  if (a.value === b.value) return 0
  if (a.value === null) return 1
  if (b.value === null) return -1
  if ((a.kind === 'currency' || a.kind === 'decimal') && typeof a.value === 'string' && typeof b.value === 'string') {
    return direction * compareDecimal(a.value, b.value)
  }
  return direction * (a.value < b.value ? -1 : 1)
}

export function query(table: TableReader, input: unknown): readonly RecordView[] | Refusal {
  const parsed = request.safeParse(input)
  if (!parsed.success) return invalid()
  const { where, order = [] } = parsed.data
  const matches = where === undefined ? undefined : compile(table, where, 0)
  if (isRefusal(matches)) return matches
  const keys = order.map(key => ({ index: table.definition.fields.findIndex(f => f.id === key.field), direction: key.direction === 'asc' ? 1 : -1 }))
  if (keys.some(key => key.index < 0) || new Set(keys.map(key => key.index)).size !== keys.length) return invalid()
  const rows: RecordView[] = []
  for (const row of ordered(table.rows)) {
    const cells = table.schema.row(row.values)
    if (isRefusal(cells)) return cells
    const view = { id: row.id, cells }
    if (matches === undefined || matches(view)) rows.push(view)
  }
  if (keys.length === 0) return rows
  return rows.sort((a, b) => {
    for (const { index, direction } of keys) {
      const left = a.cells[index], right = b.cells[index]
      if (left === undefined || right === undefined) throw new Error('Missing checked sort field')
      const result = compare(left, right, direction)
      if (result !== 0) return result
    }
    return 0
  })
}

function buckets(rows: readonly RecordView[], dimensions: readonly number[], measure: number): readonly Group[] | Refusal {
  const [first, ...rest] = dimensions
  if (first === undefined) return []
  const groups = new Map<Value, RecordView[]>()
  for (const row of rows) {
    const key = row.cells[first]?.value ?? null
    const bucket = groups.get(key) ?? []
    bucket.push(row)
    groups.set(key, bucket)
  }
  const result: Group[] = []
  for (const [key, members] of groups) {
    const children = buckets(members, rest, measure)
    if (isRefusal(children)) return children
    let seconds = 0
    for (const row of members) {
      const value = row.cells[measure]?.value
      if (typeof value === 'number') seconds += value
    }
    if (!Number.isSafeInteger(seconds)) return refuse('invalid', 'Reduce the duration total')
    result.push({ key, ids: members.map(r => r.id), seconds, children })
  }
  return result
}

export function group(table: TableReader, input: Query, dimensions: readonly string[], measure?: string): readonly Group[] | Refusal {
  const rows = query(table, input)
  return isRefusal(rows) ? rows : groupRows(table, rows, dimensions, measure)
}

export function groupRows(table: TableReader, rows: readonly RecordView[], dimensions: readonly string[], measure?: string) {
  const fields = table.definition.fields
  if (!Array.isArray(dimensions) || dimensions.length === 0 || dimensions.length > 32 || new Set(dimensions).size !== dimensions.length) return invalid()
  const indexes = dimensions.map(id => fields.findIndex(field => field.id === id))
  const time = fields.findIndex(field => field.id === measure && field.kind === 'duration')
  if (indexes.includes(-1) || (measure !== undefined && time === -1)) return invalid()
  return buckets(rows, indexes, time)
}
