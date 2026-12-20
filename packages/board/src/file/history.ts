import { actions, ArtifactId, atLeast, frozen, isRefusal, PersonId, refuse, Revision, roles, type Refusal } from '@office/core'
import { z } from 'zod'
import type { BoardReader } from '../model/frame.ts'
import { readBoard } from './snapshot.ts'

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
  readonly canReadSource?: (id: string) => boolean
}
const denied = () => refuse('not_allowed', 'Use the same editor account with full history access')
const stale = () => refuse('changed_since', 'Preview the current revision before restoring')
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, i) => byte === b[i])

function changes<Key, Value>(before: ReadonlyMap<Key, Value>, after: ReadonlyMap<Key, Value>) {
  const changed: Key[] = [], added: Key[] = [], removed: Key[] = []
  for (const [id, value] of before) {
    if (!after.has(id)) removed.push(id)
    else if (JSON.stringify(value) !== JSON.stringify(after.get(id))) changed.push(id)
  }
  for (const id of after.keys()) if (!before.has(id)) added.push(id)
  return { changed, added, removed }
}

function compare(from: BoardReader, to: BoardReader) {
  const frames = changes(from.frames, to.frames)
  const parents = frames.changed.flatMap(id => {
    const before = from.frames.get(id), after = to.frames.get(id)
    return before === undefined || after === undefined || before.parent === after.parent ? [] : [{ id, from: before.parent, to: after.parent }]
  })
  const order = { from: Array.from(from.frames.keys()), to: Array.from(to.frames.keys()) }
  return { frames, parents, order, edges: changes(from.edges, to.edges) }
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
    const from = readBoard(before), to = readBoard(after)
    if (isRefusal(from)) return from
    if (isRefusal(to)) return to
    for (const item of to.frames.values()) {
      if (item.calendar?.kind === 'records' && current?.canReadSource?.(item.calendar.source) !== true) return denied()
      if (item.sheet !== undefined && current?.canReadSource?.(item.sheet.source) !== true) return denied()
      if (item.binding !== undefined && current?.canReadSource?.(item.binding.source) !== true) return denied()
    }
    return { subject, before, after, from, to }
  }
  const preview = inspect()
  if (isRefusal(preview)) return preview
  const changes = compare(preview.from, preview.to)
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
