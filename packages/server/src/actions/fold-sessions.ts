import { NeedMore } from '../artifacts/signals.ts'
import { readAs, isRefusal, refuse, type actions, type Refusal } from '@office/core'
import { Clock, DateTime, Effect, Result, Schema } from 'effect'
import { Leases } from '../access/leases.ts'
import type { Work } from '../artifacts/keeper.ts'
import { freshKey } from '../store/together/transaction.ts'
import { answered, type Answer, type Call } from './handler.ts'

type Command = Extract<(typeof actions.session.input.Type)['command'], { readonly action: 'document.collapse' }>
interface Change {
  readonly id: string
  readonly folded: boolean
}
interface State {
  readonly session: string
  readonly sequence: number
  readonly until: number
  readonly folded: ReadonlySet<string>
  readonly past: readonly Change[]
  readonly future: readonly Change[]
}
const lifetime = 120000
const limit = 5000
const keep = 64
const unavailable = () => refuse('not_allowed', 'Start a private heading session on this document')
const stale = () => refuse('changed_since', 'Inspect the current heading session and document revision')
function advance(
  prior: State,
  command: Exclude<Command, { readonly step: 'start' }>,
  ids: ReadonlySet<string>,
  now: number,
): State | Refusal {
  const folded = new Set([...prior.folded].filter((id) => ids.has(id)))
  const past = prior.past.filter((c) => ids.has(c.id)),
    future = prior.future.filter((c) => ids.has(c.id))
  const current = { ...prior, folded, past, future }
  if (command.step === 'inspect') return current
  if (command.sequence !== prior.sequence) return stale()
  const next = { ...current, sequence: prior.sequence + 1, until: now + lifetime }
  if (command.step === 'close') return { ...next, until: now }
  if (command.step === 'set') {
    if (!ids.has(command.headingId)) return refuse('invalid', 'Choose a current heading ID from the document outline')
    if (folded.has(command.headingId) === !command.expanded) return next
    const change = { id: command.headingId, folded: !command.expanded }
    if (command.expanded) folded.delete(change.id)
    else folded.add(change.id)
    return { ...next, past: [...past, change].slice(-keep), future: [] }
  }
  const undo = command.step === 'undo',
    change = (undo ? past : future).at(-1)
  if (change === undefined) return refuse('invalid', 'There is no fold change in that direction')
  if (change.folded !== undo) folded.add(change.id)
  else folded.delete(change.id)
  return undo
    ? { ...next, past: past.slice(0, -1), future: [...future, change] }
    : { ...next, future: future.slice(0, -1), past: [...past, change] }
}
const heading = Schema.Struct({ id: Schema.String, depth: Schema.Finite, parent: Schema.optional(Schema.String) })
export function foldSessions() {
  const sessions = new Leases<State>()
  return Effect.fn('foldSession')(function* (
    work: Work,
    call: Call,
    id: string,
    command: Command,
  ): Effect.fn.Return<Answer | Refusal, NeedMore> {
    const file = yield* work.file(id, 'main', 'save')
    if (isRefusal(file)) return file
    if (file.type.name !== 'document') return refuse('unsupported', 'Select a document to fold headings')
    const { organisation_id, person_id, session_id } = call.who
    const key = JSON.stringify([organisation_id, person_id, session_id, id])
    const now = yield* Clock.currentTimeMillis
    const prior = sessions.at(key, now),
      revision = file.row.revision
    if (command.step !== 'start' && command.session !== prior?.session) return unavailable()
    if (command.step !== 'inspect' && command.revision !== revision) return stale()
    if (command.step === 'start' && prior === undefined && !sessions.hasRoomFor(call.who))
      return refuse('again', 'Close an outline session or wait for one to expire')
    if (file.role !== 'editor' && file.role !== 'owner') return unavailable()
    const outline = file.held.file.read({ what: 'outline', role: file.role, place: undefined, after: undefined, limit })
    if (isRefusal(outline)) return outline
    if (outline.next !== undefined) return refuse('unsupported', 'This outline has more than 5,000 entries')
    const headings = (outline.outline ?? []).flatMap((entry) => {
      const parsed = readAs(heading, entry)
      return Result.isSuccess(parsed) ? [parsed.success] : []
    })
    const ids = new Set(headings.map((h) => h.id))
    const next: State | Refusal =
      command.step === 'start'
        ? {
            session: freshKey('view'),
            sequence: 1,
            until: now + lifetime,
            folded: new Set<string>(),
            past: [],
            future: [],
          }
        : prior === undefined
          ? unavailable()
          : advance(prior, command, ids, now)
    if (isRefusal(next)) return next
    const hidden = new Set<string>()
    const visible: string[] = [],
      folded: string[] = []
    for (const { id: headingId, parent } of headings) {
      if (parent !== undefined && (hidden.has(parent) || next.folded.has(parent))) hidden.add(headingId)
      else visible.push(headingId)
      if (next.folded.has(headingId)) folded.push(headingId)
    }
    const closing = command.step === 'close'
    work.later(() => {
      if (closing) sessions.end(key)
      else sessions.set(key, call.who, next)
    })
    return answered(
      {
        id,
        session: next.session,
        sequence: next.sequence,
        status: closing ? 'closed' : 'active',
        expires: DateTime.formatIso(DateTime.makeUnsafe(next.until)),
        screen: { revision, visible, folded, canUndo: next.past.length > 0, canRedo: next.future.length > 0 },
      },
      [{ id, role: 'editor' }],
    )
  })
}
