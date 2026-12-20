import { actions, ArtifactId, atLeast, frozen, isRefusal, PersonId, refuse, Revision, roles, type Refusal } from '@office/core'
import { z } from 'zod'
import type { BaseReader, Row } from '../model/records.ts'
import { readBase } from './snapshot.ts'

const version = z.strictObject({ revision: Revision, bytes: z.instanceof(Uint8Array) })
const authority = z.object({
  id: ArtifactId, subject: PersonId, role: z.enum(roles), fullHistory: z.literal(true), head: version, target: version,
})
type Request = z.input<typeof actions.restore.input>
interface Snapshot { readonly revision: number; readonly bytes: Uint8Array }
interface Source {
  readonly id: string
  readonly subject: string
  readonly role: string
  readonly fullHistory: boolean
  readonly head: Snapshot
  readonly target: Snapshot
}
const denied = () => refuse('not_allowed', 'Use the same editor account with full history access')
const stale = () => refuse('changed_since', 'Preview the current revision before restoring')
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, i) => byte === b[i])

function fields(before: Row, after: Row) {
  const prior = new Map(before.values.map(value => [value.field, value.display]))
  const changed = []
  for (const value of after.values) {
    if (prior.get(value.field) !== value.display) changed.push(value.field)
    prior.delete(value.field)
  }
  return [...changed, ...prior.keys()]
}

function compare(from: BaseReader, to: BaseReader) {
  const changes = []
  for (const table of new Set([...from.tables.keys(), ...to.tables.keys()])) {
    const before = from.tables.get(table), after = to.tables.get(table)
    const previous = new Map(before?.definition.fields.map(field => [field.id, field.kind]))
    for (const field of after?.definition.fields ?? []) {
      if (previous.has(field.id) && previous.get(field.id) !== field.kind) return refuse('unsupported', 'Restore a revision with compatible field kinds')
    }
    const schema = JSON.stringify(before?.definition) !== JSON.stringify(after?.definition) ||
      JSON.stringify(from.calculations.get(table)) !== JSON.stringify(to.calculations.get(table))
    const added: string[] = [], removed: string[] = [], changed = []
    for (const [id, row] of before?.rows ?? []) {
      const prior = after?.rows.get(id)
      if (prior === undefined) removed.push(id)
      else if (JSON.stringify(prior) !== JSON.stringify(row)) changed.push({ id, fields: fields(row, prior) })
    }
    for (const id of after?.rows.keys() ?? []) if (!before?.rows.has(id)) added.push(id)
    if (schema || added.length + removed.length + changed.length > 0) changes.push({ table, schema, added, removed, changed })
  }
  return changes
}

export function history(input: Request, source: () => Source | undefined) {
  const parsed = actions.restore.input.safeParse(input)
  if (!parsed.success || parsed.data.revision === undefined || parsed.data.revision >= parsed.data.baseRevision) {
    return refuse('invalid', 'Select an earlier revision of this file')
  }
  const request = frozen(parsed.data)
  function inspect() {
    const current = source()
    const grant = authority.safeParse(current)
    if (!grant.success || grant.data.id !== request.id || !atLeast(grant.data.role, actions.restore.role)) return denied()
    const { head, target, subject } = grant.data
    if (head.revision !== request.baseRevision || target.revision !== request.revision) return stale()
    const before = new Uint8Array(head.bytes), after = new Uint8Array(target.bytes)
    const from = readBase(before), to = readBase(after)
    if (isRefusal(from)) return from
    if (isRefusal(to)) return to
    return { subject, before, after, from, to }
  }
  const preview = inspect()
  if (isRefusal(preview)) return preview
  const changes = compare(preview.from, preview.to)
  if (isRefusal(changes)) return changes
  return Object.freeze({
    changes: frozen(changes),
    restore(write: (request: Request, bytes: Uint8Array) => number | Refusal) {
      const current = inspect()
      if (isRefusal(current)) return current
      if (current.subject !== preview.subject) return denied()
      if (!same(current.before, preview.before) || !same(current.after, preview.after)) return stale()
      return write(request, current.after)
    },
  })
}
