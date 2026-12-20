import { isRefusal, lastingId, lastingNumber, placeFrom, record, refuse, type NonEmpty, type Refusal, type Touch } from '@office/core'
import { z } from 'zod'
import { fieldId } from './contact.ts'
import { tableId, tableLabel, type Base, type BaseReader } from './records.ts'
import { relationId } from './relation.ts'

export const calculatedId = lastingId('CalculatedColumn', 'd_')
const factor = lastingNumber('IntegerFactor').refine(Number.isSafeInteger)
const named = Object.freeze({ id: calculatedId, label: tableLabel })
const input = Object.freeze({ id: z.string(), label: z.string() })
export const columnInput = z.discriminatedUnion('kind', [
  record({ ...input, kind: z.literal('lookup'), relation: z.string(), field: z.string() }),
  record({ ...input, kind: z.literal('sum'), relation: z.string(), field: z.string() }),
  record({ ...input, kind: z.literal('count'), relation: z.string() }),
  record({ ...input, kind: z.literal('scale'), source: z.string(), factor: z.int() }),
  record({ ...input, kind: z.literal('add'), left: z.string(), right: z.string() }),
])
const column = z.discriminatedUnion('kind', [
  record({ ...named, kind: z.literal('lookup'), relation: relationId, field: fieldId }),
  record({ ...named, kind: z.literal('sum'), relation: relationId, field: fieldId }),
  record({ ...named, kind: z.literal('count'), relation: relationId }),
  record({ ...named, kind: z.literal('scale'), source: calculatedId, factor }),
  record({ ...named, kind: z.literal('add'), left: calculatedId, right: calculatedId }),
])
const columns = z.array(column).max(128).readonly()
export const formulas = record({ table: tableId, columns })
export const replacement = record({ table: tableId, before: columns, after: columns })
export type Column = z.output<typeof column>
export type Replacement = z.output<typeof replacement>
type Kind = 'lookup' | 'duration' | 'count'
const invalid = () => refuse('invalid', 'Choose distinct calculated columns with acyclic references, matching units and valid relation targets')

export function plan(base: BaseReader, table: string, definitions: readonly Column[]) {
  const byId = new Map(definitions.map(c => [c.id, c]))
  if (byId.size !== definitions.length) return invalid()
  const visiting = new Set<string>(), kinds = new Map<string, Kind>(), ordered: Column[] = []
  function visit(key: Column['id']): Kind | Refusal<'invalid'> {
    const known = kinds.get(key)
    if (known !== undefined) return known
    const item = byId.get(key)
    if (item === undefined || visiting.has(key)) return invalid()
    visiting.add(key)
    let kind: Kind
    if ('relation' in item) {
      const link = base.relations.get(item.relation)
      if (link?.spec.sourceTable !== table) return invalid()
      const target = base.tables.get(link.spec.targetTable)
      if (target === undefined) return invalid()
      if (item.kind === 'count') kind = 'count'
      else {
        const field = target.definition.fields.find(f => f.id === item.field)
        if (field === undefined || (item.kind === 'sum' && field.kind !== 'duration')) return invalid()
        kind = item.kind === 'lookup' ? 'lookup' : 'duration'
      }
    } else {
      const source = visit(item.kind === 'scale' ? item.source : item.left)
      if (isRefusal(source) || source === 'lookup' || (item.kind === 'add' && visit(item.right) !== source)) return invalid()
      kind = source
    }
    visiting.delete(key)
    kinds.set(key, kind)
    ordered.push(item)
    return kind
  }
  for (const col of definitions) if (isRefusal(visit(col.id))) return invalid()
  return ordered
}

export function checkCalculations(base: BaseReader, edit: Replacement) {
  if (!base.tables.has(edit.table)) return refuse('deleted', 'Choose an existing table')
  if (JSON.stringify(base.calculations.get(edit.table) ?? []) !== JSON.stringify(edit.before)) return refuse('changed_since', 'Read the current column definitions')
  const result = plan(base, edit.table, edit.after)
  return isRefusal(result) ? result : undefined
}
export function calculationTouches(_base: BaseReader, edit: Replacement): NonEmpty<Touch> {
  const used = new Set<string>()
  for (const column of [...edit.before, ...edit.after]) if ('relation' in column) used.add(column.relation)
  return [{ writes: placeFrom(edit.table + '/calculations'), what: 'content' },
    ...Array.from(used, (id): Touch => ({ uses: placeFrom(id), what: 'existence' }))]
}
export function applyCalculations(base: Base, edit: Replacement): Replacement {
  base.define(edit.table, edit.after)
  return { ...edit, before: edit.after, after: edit.before }
}
