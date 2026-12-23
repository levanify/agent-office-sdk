import { boardRooms } from './board-rooms.ts'
import { privateNotes, isRefusal, refuse, type actions, type Refusal } from '@office/core'
import type { z } from 'zod'
import { restOf } from '../access/still-stands.ts'
import { needs, notThere } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { freshKey, printOfContent } from '../store/together/transaction.ts'
import { session } from '../store/session.ts'
import type { Answer, Call, Did } from './handler.ts'
type Command = Extract<z.output<typeof actions.session.input>['command'], { readonly action: 'board.brainstorm' }>
type Reveal = NonNullable<z.output<typeof actions.edit.input>['boardReveal']>
type Batch = readonly Readonly<z.output<typeof privateNotes>[number]>[]
interface State {
  readonly session: string
  readonly sequence: number
  readonly until: number
  readonly revealAt?: string | undefined
  readonly edits: Batch
  readonly undo?: Batch | undefined
  readonly redo?: Batch | undefined
}
const lifetime = 1200000
const denied = () => refuse('not_allowed', 'Start a private brainstorm on this Board with this connection')
const stale = () => refuse('changed_since', 'Inspect the current private batch and Board revision')
function advance(previous: State, command: Exclude<Command, { readonly step: 'start' }>, now: number): State | Refusal {
  if (command.step === 'inspect') return previous
  if (command.sequence !== previous.sequence) return stale()
  const next = { ...previous, sequence: previous.sequence + 1, until: now + lifetime }
  if (command.step === 'close') return { ...next, until: now, edits: [], undo: undefined, redo: undefined }
  if (command.step === 'set') return { ...next, edits: command.edits, undo: previous.edits, redo: undefined }
  const back = command.step === 'undo'
  const edits = back ? previous.undo : previous.redo
  if (edits === undefined) return refuse('invalid', 'There is no private change in that direction')
  return { ...next, edits, undo: back ? undefined : previous.edits, redo: back ? previous.edits : undefined }
}
function reply(id: string, revision: number, state: State, closed: boolean): Answer {
  const { session, sequence, until, revealAt, edits, undo, redo } = state
  return {
    body: {
      id,
      session,
      sequence,
      expires: new Date(until).toISOString(),
      status: closed ? 'closed' : 'active',
      screen: {
        action: 'board.brainstorm',
        scope: 'board',
        revision,
        edits,
        canUndo: undo !== undefined,
        canRedo: redo !== undefined,
        ...(revealAt === undefined ? {} : { revealAt }),
      },
    },
    did: { session, sequence, rests: [{ id, role: 'editor' }] },
  }
}
function key(call: Call, id: string) {
  const { organisation_id, person_id, session_id } = call.who
  return JSON.stringify([organisation_id, person_id, id, call.approved === undefined ? session_id : call.connection])
}
export function boardSessions() {
  const states = new Map<string, State>()
  function current(identity: string, now: number) {
    for (const [key, state] of states) if (state.until <= now) states.delete(key)
    return states.get(identity)
  }
  function control(work: Work, call: Call, id: string, command: Command, did?: Did): Answer | Refusal {
    const file = work.file(id, 'main', 'save')
    if (isRefusal(file)) return file
    if (file.row.gone) return notThere()
    if (file.type.name !== 'board') return refuse('unsupported', 'Choose a Board for a private brainstorm')
    const no = needs(file.role, 'editor')
    if (no !== undefined) return no
    const identity = key(call, id),
      now = Date.now(),
      prior = current(identity, now)
    const revision = file.held.revision
    if (did !== undefined) {
      if (!prior || did['session'] !== prior.session) return denied()
      if (did['sequence'] !== prior.sequence) return stale()
      return reply(id, revision, prior, false)
    }
    if (command.step !== 'inspect' && revision !== command.revision) return stale()
    if (command.step === 'start') {
      if (prior && (command.revealAt === undefined || command.revealAt === prior.revealAt))
        return reply(id, revision, prior, false)
      if (prior || states.size >= 128) return refuse('again', 'Close a private brainstorm or wait for it to expire')
      if (command.revealAt !== undefined && Date.parse(command.revealAt) >= now + lifetime)
        return refuse('invalid', 'Choose a reveal time within 20 minutes')
      const next = {
        session: freshKey('idea'),
        sequence: 1,
        until: now + lifetime,
        edits: [],
        revealAt: command.revealAt,
      }
      work.later(() => states.set(identity, next))
      return reply(id, revision, next, false)
    }
    if (!prior || prior.session !== command.session) return denied()
    const next = advance(prior, command, now)
    if (isRefusal(next)) return next
    const closed = command.step === 'close'
    work.later(() => {
      if (closed) states.delete(identity)
      else states.set(identity, next)
    })
    return reply(id, revision, next, closed)
  }
  async function reveal(
    work: Work,
    call: Call,
    file: Opened,
    request: Reveal,
    edits: readonly unknown[],
  ): Promise<Refusal | undefined> {
    const identity = key(call, file.row.id),
      now = Date.now(),
      state = current(identity, now)
    if (file.type.name !== 'board' || !state || state.session !== request.session) return denied()
    if (state.sequence !== request.sequence) return stale()
    if (state.revealAt !== undefined && Date.parse(state.revealAt) > now)
      return refuse('not_allowed', 'Wait until your chosen reveal time')
    const proposed = privateNotes.safeParse(edits)
    if (!proposed.success || state.edits.length === 0 || printOfContent(proposed.data) !== printOfContent(state.edits))
      return refuse('invalid', 'Reveal exactly the current private batch')
    if (call.via === 'agent') {
      if (
        call.approved !== undefined &&
        !(await work.tx.all(session.mine, {})).some((s) => s.id === call.connection && !s.only_reads)
      )
        return denied()
      call.confirmations.ask({
        says: 'Reveal private notes to everyone who can read this Board',
        belongsTo: { id: file.row.id, revision: file.held.revision, request, notes: printOfContent(state.edits) },
        items: [
          {
            name: file.row.title,
            detail: state.edits.length + ' private notes will become visible in the file and its history.',
          },
        ],
        rests: [restOf(file)],
      })
    }
    work.later(() => states.delete(identity))
    return undefined
  }
  return { control, reveal, rooms: boardRooms() }
}
export type BoardSessions = ReturnType<typeof boardSessions>
