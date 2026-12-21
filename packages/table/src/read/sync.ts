import { listOf, record, refuse } from '@office/core'
import { z } from 'zod'
import { assignment } from '../model/contact.ts'
import type { BaseReader } from '../model/records.ts'
import { sourceKey } from '../model/sync.ts'

export function outgoing(state: BaseReader | undefined, table: string, source: string, key: string) {
  const item = state?.mappings.get(sourceKey(table, source, key))
  if (item === undefined) return refuse('deleted', 'Choose a synchronized source key')
  const prior = item.remote
  if (prior === null) return []
  const current = state?.tables.get(item.table)?.rows.get(item.id)
  if (current === undefined) return refuse('deleted', 'Choose an existing record')
  return current.values.filter((v, i) => v.display !== prior.values[i]?.display)
}

const sourceRow = record({ source: z.string().min(1), key: z.string().min(1), values: listOf(assignment) })
interface Candidate { readonly field: string; readonly source: string; readonly display: string | null }
export function consolidate(key: string, rows: readonly z.input<typeof sourceRow>[]) {
  const parsed = listOf(sourceRow).safeParse(rows)
  if (!parsed.success || typeof key !== 'string' || key === '') return refuse('invalid', 'Supply a source key and rows with field values')
  const seen = new Set<string>(), values = new Map<string, Candidate>(), conflicts: Candidate[] = []
  for (const row of parsed.data) {
    const identity = JSON.stringify([row.source, row.key])
    if (seen.has(identity) || new Set(row.values.map(v => v.field)).size !== row.values.length) return refuse('invalid', 'Remove duplicate keys or fields in each source')
    seen.add(identity)
    if (row.key !== key) continue
    for (const cell of row.values) {
      const prior = values.get(cell.field)
      const candidate = { ...cell, source: row.source }
      if (prior === undefined) values.set(cell.field, candidate)
      else if (prior.display !== cell.display) conflicts.push(candidate)
    }
  }
  return { fields: Array.from(values.values()), conflicts }
}
