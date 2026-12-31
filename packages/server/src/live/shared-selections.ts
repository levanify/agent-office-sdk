import { DateTime } from 'effect'
import { isRefusal, refuse, type actions, type Change, type PersonHere, type Refusal } from '@office/core'
import { hasRoom } from '../access/leases.ts'
import { nameOfFile } from '../artifacts/held.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import { listedPeople } from './listed-people.ts'
import { freshKey, freshId, type Entered } from '../store/together/transaction.ts'

type Command = (typeof actions.session.input.Type)['command']
type Selection = Extract<Command, { readonly action: 'join' | 'observe' | 'select' | 'leave' }>
export const isSelection = (command: Command) =>
  command.action === 'join' || command.action === 'observe' || command.action === 'select' || command.action === 'leave'
interface Caller {
  readonly who: Entered
  readonly connection: string
  readonly changeId: string
}
interface Active {
  readonly room: string
  readonly organization: string
  readonly host: string
  readonly line: string
  readonly person: PersonHere
  readonly session: string
  readonly sequence: number
  readonly until: number
}
type Body = Readonly<Record<string, unknown>>
interface Receipt {
  readonly room: string
  readonly organization: string
  readonly host: string
  readonly until: number
  readonly body: Body
}
const life = 30000
const limit = 500
const unavailable = () => refuse('not_allowed', 'Join a live selection session for this file first')
const stale = () => refuse('changed_since', 'Read the current selection and file revision before moving the selection')
const noSelection = (type: string) =>
  refuse(
    'invalid',
    type === 'document' ? 'Choose a paragraph or words in one paragraph' : 'Choose cells in a visible named sheet',
  )
const receipt = (room: string, call: Caller) => JSON.stringify([room, call.who.session_id, call.changeId])
const selected = (person: PersonHere, place: string | undefined): PersonHere => ({
  id: person.id,
  name: person.name,
  colour: person.colour,
  connection: person.connection,
  ...(place === undefined ? {} : { place }),
})
export class SharedSelections {
  readonly #sessions = new Map<string, Active>()
  readonly #receipts = new Map<string, Receipt>()
  readonly #now: () => number
  readonly #people: (room: string) => readonly PersonHere[]
  readonly #publish: (room: string) => void
  constructor(now: () => number, people: (room: string) => readonly PersonHere[], publish: (room: string) => void) {
    this.#now = now
    this.#people = people
    this.#publish = publish
  }
  people(room: string): readonly PersonHere[] {
    const now = this.#now()
    return [...this.#sessions.values()].flatMap((s) => (s.room === room && s.until > now ? [s.person] : []))
  }
  repeat({ held }: Opened, call: Caller): Body | Refusal {
    const previous = this.#receipts.get(receipt(nameOfFile(held.key), call))
    return previous === undefined || previous.until <= this.#now() ? unavailable() : previous.body
  }
  change(work: Work, { held, row }: Opened, call: Caller, command: Selection): Body | Refusal {
    const { who } = call
    const room = nameOfFile(held.key)
    this.expire()
    const now = this.#now()
    let next: Active
    if (command.action === 'join') {
      if (held.revision !== command.baseRevision) return stale()
      const place = held.file.selectionAt(command.selection)
      if (isRefusal(place)) return place
      if (place === undefined) return noSelection(row.type)
      if (
        !hasRoom(
          [...this.#sessions.values()].map((s) => ({ organisation_id: s.organization, person_id: s.person.id })),
          who,
        ) ||
        [...this.#sessions.values()].some((s) => s.room === room && s.host === who.session_id)
      )
        return refuse('again', 'Leave your previous selection or wait for it to expire')
      next = {
        room,
        organization: who.organisation_id,
        host: who.session_id,
        line: call.connection,
        person: {
          id: who.person_id,
          name: who.kind === 'web' ? who.person : who.person + ' (agent)',
          colour: who.colour,
          connection: freshId('n'),
          place,
        },
        session: freshKey('selection'),
        sequence: 1,
        until: now + life,
      }
    } else {
      const prior = this.#sessions.get(command.session)
      if (
        prior === undefined ||
        prior.room !== room ||
        prior.host !== who.session_id ||
        prior.person.id !== who.person_id
      )
        return unavailable()
      if (command.action === 'observe') next = prior
      else {
        if (command.sequence !== prior.sequence) return stale()
        if (command.action === 'leave') next = { ...prior, sequence: prior.sequence + 1, until: now }
        else {
          if (command.baseRevision !== held.revision) return stale()
          const place = held.file.selectionAt(command.selection)
          if (isRefusal(place)) return place
          if (place === undefined) return noSelection(row.type)
          next = { ...prior, person: selected(prior.person, place), sequence: prior.sequence + 1, until: now + life }
        }
      }
    }
    const leaving = command.action === 'leave'
    const visible = (person: PersonHere) =>
      person.place === undefined ? undefined : held.file.selectionAddress(person.place)
    const selection = visible(next.person)
    const people = this.#people(room)
      .filter((person) => person.connection !== next.person.connection)
      .map((person) => {
        const at = visible(person)
        return { name: person.name, ...(at === undefined ? {} : { selection: at }) }
      })
    const body = {
      id: row.id,
      session: next.session,
      sequence: next.sequence,
      expires: DateTime.formatIso(DateTime.makeUnsafe(next.until)),
      revision: held.revision,
      ...(leaving
        ? { status: 'left' }
        : { status: 'selecting', ...listedPeople(people), ...(selection === undefined ? {} : { selection }) }),
    }
    work.later(() => {
      const own = [...this.#receipts].filter(([, item]) => item.organization === who.organisation_id)
      if (own.length >= limit && own[0] !== undefined) this.#receipts.delete(own[0][0])
      this.#receipts.set(receipt(room, call), {
        room,
        organization: who.organisation_id,
        host: next.host,
        until: leaving ? now + life : next.until,
        body,
      })
      if (command.action === 'observe') return
      if (leaving) this.#sessions.delete(next.session)
      else this.#sessions.set(next.session, next)
      this.#publish(room)
    })
    return body
  }
  refresh(room: string, file: OpenFile, change: Change): boolean {
    let changed = false
    for (const [key, active] of this.#sessions) {
      const { place } = active.person
      if (active.room !== room || place === undefined) continue
      const next = file.selectionAfter(place, change.recorded)
      if (next === place) continue
      this.#sessions.set(key, { ...active, person: selected(active.person, next) })
      changed = true
    }
    return changed
  }
  disconnected(room: string, line: string, host: string, stillHere: boolean): void {
    for (const [key, item] of this.#sessions)
      if (item.room === room && (item.line === line || (!stillHere && item.host === host))) this.#sessions.delete(key)
    for (const [key, item] of this.#receipts) if (item.room === room && item.host === host) this.#receipts.delete(key)
  }
  forget(organization: string): void {
    this.#clear((item) => item.organization === organization)
  }
  expire(): void {
    const now = this.#now()
    this.#clear((item) => item.until <= now)
  }
  #clear(drop: (item: Pick<Active, 'organization' | 'until'>) => boolean): void {
    const changed = new Set<string>()
    for (const [key, item] of this.#sessions)
      if (drop(item)) {
        this.#sessions.delete(key)
        changed.add(item.room)
      }
    for (const [key, item] of this.#receipts) if (drop(item)) this.#receipts.delete(key)
    for (const room of changed) this.#publish(room)
  }
}
