import { ArtifactId, atLeast, Change, isRefusal, OpenArtifact, PersonId, placesIn, refuse, Revision, roles, type ArtifactType } from '@office/core'
import { z } from 'zod'
import { readBase } from '../file/snapshot.ts'
import { recordId, tableId, type Base, type BaseReader, type Row } from '../model/records.ts'

const format = z.strictObject({ id: ArtifactId, table: tableId, prefix: z.string().max(64).refine(value => value.isWellFormed()), digits: z.int().min(1).max(20) })
const authority = z.object({ id: ArtifactId, subject: PersonId, role: z.enum(roles), fullHistory: z.literal(true) })
const history = z.object({ revision: Revision, bytes: z.instanceof(Uint8Array), changes: z.array(Change) })
const stale = () => refuse('changed_since', 'Read the complete committed history for this revision')
const invalid = () => refuse('invalid', 'Use recorded changes with a valid commit time and author')
export type Sequence = z.input<typeof format>
export interface AuditHistory {
  readonly id: string
  readonly subject: string
  readonly role: string
  readonly fullHistory: boolean
  readonly revision: number
  readonly bytes: Uint8Array
  readonly changes: readonly Change[]
}
type Stamp = Pick<Change, 'by' | 'byName' | 'via' | 'at' | 'revision'>
export interface Entry {
  readonly id: Row['id']
  readonly number: number
  readonly display: string
  readonly created: Stamp
  readonly modified: Stamp
}

export function auditFields(type: ArtifactType<string, BaseReader, Base>, input: Sequence, source: () => AuditHistory | undefined) {
  const request = format.safeParse(input)
  if (!request.success) return refuse('invalid', 'Choose a table, a prefix up to 64 characters and a digit width from 1 to 20')
  const { id, table, prefix, digits } = request.data
  const current = source()
  const grant = authority.safeParse(current)
  if (!grant.success || grant.data.id !== id || !atLeast(grant.data.role, 'editor')) return refuse('not_allowed', 'Use unrestricted history access for this file')
  const parsed = history.safeParse(current)
  if (!parsed.success) return invalid()
  const { revision, bytes, changes } = parsed.data
  const snapshot = readBase(bytes)
  if (isRefusal(snapshot)) return snapshot
  const file = new OpenArtifact(type, type.empty(snapshot.title))
  const moment = z.iso.datetime({ offset: true })
  const seen = new Map<string, Change>(), requests = new Set<string>()
  const entries = new Map<Row['id'], Entry>()
  for (const change of changes) {
    const prior = seen.get(change.id)
    if (prior !== undefined) {
      if (JSON.stringify(change) !== JSON.stringify(prior)) return stale()
      continue
    }
    if (change.revision !== seen.size + 1 || requests.has(change.changeId)) return stale()
    if (change.by.trim() === '' || change.changeId === '' || !moment.safeParse(change.at).success) return invalid()
    seen.set(change.id, change)
    requests.add(change.changeId)
    const accepted = file.accept(change.recorded.edits, undefined, {}, 'undo')
    if ('refusal' in accepted) return accepted.refusal
    const { by, byName, via, at } = change
    const modified = { by, byName, via, at, revision: change.revision }
    for (const touch of accepted.touched) {
      if (!('writes' in touch)) continue
      const [key, row] = placesIn(touch.writes)
      if (key !== table) continue
      const record = recordId.safeParse(row)
      if (!record.success || !file.reader.tables.get(table)?.rows.has(record.data)) continue
      const existing = entries.get(record.data)
      if (existing !== undefined) {
        entries.set(record.data, { ...existing, modified })
      } else {
        const number = entries.size + 1
        entries.set(record.data, { id: record.data, number, display: prefix + String(number).padStart(digits, '0'), created: modified, modified })
      }
    }
  }
  if (seen.size !== revision) return stale()
  const rebuilt = file.save()
  if (rebuilt.length !== bytes.length || rebuilt.some((byte, index) => bytes[index] !== byte)) return stale()
  const target = snapshot.tables.get(table)
  if (target === undefined) return refuse('deleted', 'Choose an existing table')
  const rows = Array.from(entries.values()).filter(item => target.rows.has(item.id))
  return rows.length === target.rows.size ? rows : stale()
}
