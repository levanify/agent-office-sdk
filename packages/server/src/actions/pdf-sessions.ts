import { Clock, DateTime, Effect } from 'effect'
import { NeedMore } from '../artifacts/signals.ts'
import { isRefusal, refuse, type actions, type Refusal } from '@office/core'
import type { Navigation } from '@office/pdf'
import { freshKey } from '../store/together/transaction.ts'
import { Leases } from '../access/leases.ts'
import type { Work } from '../artifacts/keeper.ts'
import { answered, type Answer, type Call } from './handler.ts'

type Motion = Extract<(typeof actions.session.input.Type)['command'], { readonly action: 'pdf.navigate' }>
interface Position {
  readonly session: string
  readonly sequence: number
  readonly until: number
  readonly revision: number
  readonly past: readonly Navigation[]
  readonly current: Navigation
  readonly future: readonly Navigation[]
}
const unavailable = () => refuse('not_allowed', 'Start a private navigation session on this PDF')
const stale = () => refuse('changed_since', 'Inspect the current PDF session or start a new one on this revision')
const lease = 120_000
const keep = 64

function move(
  position: Position,
  command: Exclude<Motion, { readonly step: 'start' }>,
  now: number,
): Position | Refusal {
  if (!('sequence' in command)) return position
  if (position.sequence !== command.sequence) return stale()
  const next = { ...position, sequence: position.sequence + 1, until: now + lease }
  if (command.step === 'close') return { ...next, until: now }
  if (command.step === 'set')
    return { ...next, current: command.view, past: [...position.past, position.current].slice(-keep), future: [] }
  const back = command.step === 'back'
  const source = back ? position.past : position.future
  const current = source.at(-1)
  if (current === undefined) return refuse('invalid', 'There is no page in that direction')
  return back
    ? { ...next, current, past: source.slice(0, -1), future: [...position.future, position.current] }
    : { ...next, current, past: [...position.past, position.current], future: source.slice(0, -1) }
}

export function pdfSessions() {
  const sessions = new Leases<Position>()
  return Effect.fn('pdfSession')(function* (
    work: Work,
    call: Call,
    id: string,
    command: Motion,
  ): Effect.fn.Return<Answer | Refusal, NeedMore> {
    const opened = yield* work.file(id, 'main', 'save')
    if (isRefusal(opened)) return opened
    const project = opened.held.file.pdfViewport
    if (opened.type.name !== 'pdf' || project === undefined)
      return refuse('unsupported', 'Choose a PDF for private navigation')
    const now = yield* Clock.currentTimeMillis
    const { organisation_id, person_id, session_id } = call.who
    const key = JSON.stringify([organisation_id, person_id, session_id, id])
    const prior = sessions.at(key, now)
    const revision = opened.row.revision
    let position: Position | Refusal
    if (command.step === 'start') {
      if (command.revision !== revision) return stale()
      if (prior === undefined && !sessions.hasRoomFor(call.who))
        return refuse('again', 'Close a PDF session or wait for it to expire')
      position = {
        session: freshKey('view'),
        revision,
        sequence: 1,
        current: command.view,
        past: [],
        future: [],
        until: now + lease,
      }
    } else {
      if (prior === undefined || command.session !== prior.session) return unavailable()
      if (revision !== prior.revision) return stale()
      position = move(prior, command, now)
    }
    if (isRefusal(position)) return position
    const result = project(position.current)
    if (isRefusal(result)) return result
    const {
      session,
      sequence,
      until,
      current: { page, zoom },
      past,
      future,
    } = position
    const { frame, matrix, inverse } = result
    const closing = command.step === 'close'
    const updated = position
    work.later(() => {
      if (closing) sessions.end(key)
      else sessions.set(key, call.who, updated)
    })
    return answered(
      {
        id,
        session,
        sequence,
        expires: DateTime.formatIso(DateTime.makeUnsafe(until)),
        status: closing ? 'closed' : 'active',
        screen: { page, zoom, frame, matrix, inverse, canBack: past.length > 0, canForward: future.length > 0 },
      },
      [{ id, role: 'editor' }],
    )
  })
}
