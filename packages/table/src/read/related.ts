import { isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { recordId, type BaseReader } from '../model/records.ts'
import { relationId } from '../model/relation.ts'
import type { ContactValue } from '../model/contact.ts'

const missing = () => refuse('deleted', 'Choose an existing relation, record and target field')
function resolve(base: BaseReader | undefined, relation: string, id: string) {
  const key = relationId.safeParse(relation), row = recordId.safeParse(id)
  if (!key.success || !row.success) return refuse('invalid', 'Supply a relation ID and a record ID')
  const link = base?.relations.get(key.data)
  if (base === undefined || link === undefined) return missing()
  const source = base.tables.get(link.spec.sourceTable), target = base.tables.get(link.spec.targetTable)
  if (source === undefined || target === undefined) return missing()
  return { link, source, target, row: row.data }
}

const linkDirection = z.enum(['forward', 'reverse'])

export function links(base: BaseReader | undefined, relation: string, id: string, direction: 'forward' | 'reverse') {
  const data = resolve(base, relation, id)
  if (isRefusal(data)) return data
  const { link, source, target, row } = data
  if (!linkDirection.safeParse(direction).success) return refuse('invalid', 'Choose forward or reverse links')
  if (direction === 'forward') return source.rows.has(row) ? Array.from(link.forward.get(row) ?? []) : missing()
  return target.rows.has(row) ? Array.from(link.reverse.get(row) ?? []).sort() : missing()
}

export function related(base: BaseReader | undefined, relation: string, id: string, field: string) {
  const data = resolve(base, relation, id)
  if (isRefusal(data)) return data
  const { link, source, target, row } = data
  const index = target.definition.fields.findIndex(f => f.id === field)
  const spec = target.definition.fields[index]
  if (!source.rows.has(row) || spec === undefined) return missing()
  const values: ContactValue['value'][] = []
  let seconds = 0
  for (const key of link.forward.get(row) ?? []) {
    const item = target.rows.get(key)
    if (item === undefined) return missing()
    const cells = target.schema.row(item.values)
    if (isRefusal(cells)) return cells
    const value = cells[index]?.value ?? null
    values.push(value)
    if (spec.kind === 'duration' && typeof value === 'number') seconds += value
  }
  if (!Number.isSafeInteger(seconds)) return refuse('invalid', 'Reduce the linked duration total')
  return { values, count: values.length, seconds: spec.kind === 'duration' ? seconds : undefined }
}
