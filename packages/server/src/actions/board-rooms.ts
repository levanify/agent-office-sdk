import { isRefusal, refuse, type actions, type Refusal, type RawEdit } from '@office/core'
import type { z } from 'zod'
import { Leases } from '../access/leases.ts'
import { needs, rankOf } from '../access/roles.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { sharing } from '../store/together/sharing.ts'
import { freshKey } from '../store/together/transaction.ts'
import type { Answer, Call, Did } from './handler.ts'

type Command = Extract<z.output<typeof actions.session.input>['command'], { readonly action: 'board.breakout' }>
type Start = Extract<Command, { readonly step: 'start' }>
type Place = NonNullable<z.output<typeof actions.edit.input>['boardRoom']>
interface Group {
  readonly id: string
  readonly frames: readonly string[]
  readonly members: ReadonlySet<string>
}
interface Seat {
  readonly sequence: number
  readonly room?: string | undefined
  readonly mainFrame?: string | undefined
}
interface Meeting {
  readonly session: string
  readonly host: string
  readonly until: number
  readonly groups: readonly Group[]
  readonly seats: ReadonlyMap<string, Seat>
}
const denied = () => refuse('not_allowed', 'Use your assigned breakout room on Boards you can still edit')
const stale = () => refuse('changed_since', 'Check your current room assignment and the latest Board revisions')
const invalid = () => refuse('invalid', 'Choose distinct room Boards and visible root frames')
const key = (call: Call, id: string) => JSON.stringify([call.who.organisation_id, id])
function board(work: Work, id: string) {
  const file = work.file(id, 'main', 'source')
  if (isRefusal(file) || file.row.gone || file.type.name !== 'board' || needs(file.role, 'editor')) return denied()
  return file
}
function frame(file: Opened, id: string) {
  if (file.role === undefined) return undefined
  const part = file.held.file.read({ what: 'object', place: id, limit: 1, after: undefined, role: file.role })
  if (isRefusal(part)) return undefined
  const item = part.objects?.[0]
  return item?.id === id && item.frame ? item : undefined
}
function shown(file: Opened, group: Group) {
  const frames = []
  for (const id of group.frames) {
    const item = frame(file, id)
    if (item?.frame?.parent !== null || item.frame.hidden) return undefined
    frames.push({ id, label: item.text, locked: item.frame.locked })
  }
  return { id: file.row.id, revision: file.held.revision, frames }
}
function gather(work: Work, groups: readonly { readonly id: string }[]) {
  work.needed(groups.map((group) => ({ artifact: group.id, branch: 'main', how: 'source' })))
}
async function stillOwns(work: Work, id: string, host: string) {
  return (await work.tx.all(sharing.readers, { artifact: id })).some((r) => r.id === host && r.role >= rankOf('owner'))
}
async function assignments(work: Work, main: Opened, command: Start) {
  if (main.role !== 'owner') return denied()
  const ids = new Set(command.groups.map((g) => g.id))
  if (ids.has(main.row.id) || ids.size !== command.groups.length) return invalid()
  gather(work, command.groups)
  const readers = (await work.tx.all(sharing.readers, { artifact: main.row.id })).filter(
    (r) => r.role >= rankOf('editor'),
  )
  const groups: Group[] = []
  for (const { id, revision, frames, members } of command.groups) {
    const file = board(work, id)
    if (isRefusal(file) || file.role !== 'owner') return denied()
    if (file.held.revision !== revision) return stale()
    const editors = new Set(
      (await work.tx.all(sharing.readers, { artifact: id })).filter((r) => r.role >= rankOf('editor')).map((r) => r.id),
    )
    const assigned = new Set<string>()
    for (const member of members) {
      const matches = readers.filter((r) => r.id === member || r.email.toLowerCase() === member.toLowerCase())
      const [person] = matches
      if (!person || matches.length !== 1 || !editors.has(person.id)) return denied()
      assigned.add(person.id)
    }
    const group = { id, frames, members: assigned }
    if (new Set(frames).size !== frames.length || !shown(file, group)) return invalid()
    groups.push(group)
  }
  return groups
}
function seat(meeting: Meeting, call: Call): Seat {
  return meeting.seats.get(call.who.session_id) ?? { sequence: 1 }
}
function allowed(meeting: Meeting, who: string) {
  return meeting.groups.filter((g) => meeting.host === who || g.members.has(who))
}
async function reply(
  work: Work,
  call: Call,
  main: Opened,
  meeting: Meeting,
  position: Seat,
  closed: boolean,
): Promise<Answer | Refusal> {
  const { session, until } = meeting,
    { room, sequence, mainFrame } = position
  const id = main.row.id
  const groups = []
  let current
  const assigned = closed ? [] : allowed(meeting, call.who.person_id)
  gather(work, assigned)
  for (const group of assigned) {
    const file = board(work, group.id)
    if (isRefusal(file) || !(await stillOwns(work, group.id, meeting.host))) continue
    const view = shown(file, group)
    if (!view) continue
    groups.push({ id: group.id, title: file.row.title })
    if (!closed && room === group.id) current = view
  }
  if (!closed && room !== undefined && !current) return denied()
  return {
    body: {
      id,
      session,
      sequence,
      status: closed ? 'closed' : 'active',
      expires: new Date(until).toISOString(),
      screen: {
        action: 'board.breakout',
        revision: main.held.revision,
        host: meeting.host === call.who.person_id,
        groups,
        ...(mainFrame === undefined ? {} : { mainFrame }),
        ...(current ? { current } : {}),
      },
    },
    did: { session, sequence, rests: [{ id, role: 'editor' }] },
  }
}
export function boardRooms() {
  const meetings = new Leases<Meeting>()
  const current = (call: Call, id: string) => meetings.at(key(call, id), Date.now())
  async function control(work: Work, call: Call, id: string, command: Command, did?: Did): Promise<Answer | Refusal> {
    const main = board(work, id)
    if (isRefusal(main)) return main
    const prior = current(call, id)
    const identity = key(call, id),
      who = call.who.person_id
    if (!did && command.step === 'start') {
      if (command.revision !== main.held.revision) return stale()
      const groups = await assignments(work, main, command)
      if (isRefusal(groups)) return groups
      if (prior || !meetings.hasRoomFor(call.who))
        return refuse('again', 'Close the current rooms or wait until they expire')
      const meeting = {
        session: freshKey('rooms'),
        host: who,
        until: Date.now() + 3600000,
        groups,
        seats: new Map<string, Seat>(),
      }
      work.later(() => meetings.set(identity, call.who, meeting))
      return reply(work, call, main, meeting, { sequence: 1 }, false)
    }
    if (!prior || allowed(prior, who).length === 0 || !(await stillOwns(work, id, prior.host))) return denied()
    const before = seat(prior, call)
    if (did) {
      if (did['session'] !== prior.session) return denied()
      if (did['sequence'] !== before.sequence) return stale()
      return reply(work, call, main, prior, before, false)
    }
    if (command.step === 'inspect') return reply(work, call, main, prior, before, false)
    if (command.step === 'start' || command.session !== prior.session) return denied()
    if (command.sequence !== before.sequence) return stale()
    const sequence = before.sequence + 1
    if (command.step === 'close') {
      if (who !== prior.host) return denied()
      work.later(() => meetings.end(identity))
      return reply(work, call, main, prior, { sequence }, true)
    }
    let next: Seat = { sequence, mainFrame: before.mainFrame }
    if (command.step === 'join') {
      if (command.revision !== main.held.revision) return stale()
      if (before.room === undefined && command.mainFrame !== undefined && !frame(main, command.mainFrame))
        return invalid()
      next = {
        sequence,
        room: command.room,
        mainFrame: before.room === undefined ? command.mainFrame : before.mainFrame,
      }
    }
    if (prior.seats.size >= 512 && !prior.seats.has(call.who.session_id)) return refuse('again', 'This meeting is full')
    const seats = new Map(prior.seats).set(call.who.session_id, next)
    const owner = { organisation_id: call.who.organisation_id, person_id: prior.host }
    work.later(() => meetings.set(identity, owner, { ...prior, seats }))
    return reply(work, call, main, prior, next, false)
  }
  async function check(
    work: Work,
    call: Call,
    at: Place,
    id: string,
    edits: readonly RawEdit[],
  ): Promise<Refusal | undefined> {
    const [edit] = edits
    if (edits.length !== 1 || edit?.edit !== 'renameFrame') return refuse('invalid', 'Rename one assigned room frame')
    const main = board(work, at.id)
    if (isRefusal(main)) return main
    const meeting = current(call, at.id)
    if (!meeting || meeting.session !== at.session) return denied()
    const position = seat(meeting, call)
    if (position.sequence !== at.sequence) return stale()
    const group = allowed(meeting, call.who.person_id).find((g) => g.id === id)
    if (
      position.room !== id ||
      !group ||
      !(await stillOwns(work, at.id, meeting.host)) ||
      !(await stillOwns(work, id, meeting.host))
    )
      return denied()
    const file = board(work, id)
    if (isRefusal(file)) return file
    const chosen = shown(file, group)?.frames.find((f) => f.id === edit['id'])
    if (!chosen) return denied()
    if (chosen.locked) return refuse('locked', 'Unlock this room frame first')
    return undefined
  }
  return { control, check }
}
