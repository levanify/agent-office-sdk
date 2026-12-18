import { isRefusal, placesIn, refuse, type Place, type PersonHere, type Refusal } from '@office/core'
import { mayOpenDraft, needs, notThere } from '../access/roles.ts'
import { freshen } from '../artifacts/save.ts'
import { nameOfFile, type Hold } from '../artifacts/held.ts'
import type { How, Keeper, Opened, Opener, Saved, Work, World } from '../artifacts/keeper.ts'
import { artifact as artifacts } from '../store/artifact.ts'
import { draft } from '../store/draft.ts'
import { request } from '../store/request.ts'
import { DoorShut, freshId, type Database, type Entered } from '../store/together/transaction.ts'
import type { Change } from '@office/core'
import { Connection, type Line } from './connection.ts'
import { Tickets } from './tickets.ts'

interface At { readonly artifact: string; readonly branch: string; readonly key: string; readonly id: string; readonly who: Entered }
export interface NoHold { readonly reason: string; readonly message: string; readonly by?: string }
type Then = (opened: Opened, who: Entered, missed: readonly Change[] | undefined) => void
interface Left { readonly at: number; readonly room: string; readonly connection: string }
const afterLeaving = 10_000

export class Rooms {
  readonly tickets = new Tickets()
  readonly #keeper: Keeper
  readonly #database: Database
  readonly #rooms = new Map<string, Set<Connection>>()
  readonly #every = new Set<Connection>()
  #left: readonly Left[] = []
  #number = 0
  constructor(keeper: Keeper, database: Database) { this.#keeper = keeper; this.#database = database }

  get world(): World { return this.#keeper.world }
  get connections(): number { return this.#every.size }
  nextNumber(): number { return ++this.#number }
  connect(line: Line): Connection {
    const connection = new Connection(this, line)
    this.#every.add(connection)
    return connection
  }
  saved({ key, change, held }: Saved): void { for (const connection of this.#in(nameOfFile(key))) connection.heard(change, held.file) }
  isOpen(name: string): boolean { return this.#rooms.has(name) }

  async work<T>(key: string, artifact: string, branch: string, how: How, run: (work: Work) => Promise<T | Refusal>): Promise<T | Refusal> {
    const open: Opener = (go) => this.#database.as(key, (tx, who) => go(tx, { organisation: who.organisation_id, who }))
    const ifMayOpen = async (work: Work): Promise<T | Refusal> => { const main = branch === 'main' ? undefined : work.file(artifact, branch); return (isRefusal(main) ? main : main === undefined ? undefined : mayOpenDraft(await work.tx.one(draft.one, { id: branch }), main)) ?? run(work) }
    try { return await this.#keeper.work(open, [{ artifact, branch, how }], ifMayOpen) } catch (error) {
      if (error instanceof DoorShut && error.reason === 'no_session') return refuse('no_session', 'Sign in again. This session has ended')
      throw error
    }
  }
  look(key: string, artifact: string, branch: string, then: Then, revision: number | undefined): Promise<true | Refusal> {
    return this.work(key, artifact, branch, 'look', async (work) => {
      const { who } = work.asking, opened = work.file(artifact, branch)
      if (isRefusal(opened)) return opened
      if (who === undefined || opened.role === undefined) return notThere()
      if (opened.row.gone) return refuse('deleted', 'This file is in the bin')
      if (await work.tx.tell(artifacts.renew, { id: artifact, server: this.world.server, lease: this.world.leaseSeconds }) === 0) return refuse('moved', 'Another server has this file open just now')
      if (branch === 'main' && !who.only_reads) {
        const id = freshId('q')
        await work.tx.tell(request.add, { id })
        await freshen(work, opened, { via: 'system', connection: who.session_id, request: id, changeId: '' })
      }
      const { held } = opened, known = revision !== undefined && revision >= 0 && revision <= held.revision
      if (known) await work.reach(held, revision)
      work.later(() => { then(opened, who, known ? held.after(revision) : undefined) })
      return true
    })
  }
  joined(connection: Connection, opened: Opened): readonly PersonHere[] {
    const { here } = connection, name = nameOfFile(opened.held.key), there = this.#rooms.get(name) ?? new Set<Connection>()
    if (here === undefined) return []
    this.#rooms.set(name, there)
    const isNew = !there.has(connection)
    there.add(connection)
    if (isNew) {
      for (const left of this.#left) if (left.room === name && left.connection.split(':')[0] === here.who.session_id) this.#drop(left)
      this.#tell(name, connection)
    }
    return this.#people(name)
  }
  personAt(opened: Opened, connection: string): PersonHere | undefined {
    const held = [...opened.held.holds.values()].find((h) => h.connection === connection)
    return this.#people(nameOfFile(opened.held.key)).find((p) => p.connection === connection) ?? (held === undefined ? undefined : personOf(held))
  }
  tellPeople(here: At): void { this.#tell(roomOf(here), undefined) }

  async hold(here: At, id: string, place: Place): Promise<NoHold | undefined> {
    const answer = await this.work(here.key, here.artifact, here.branch, 'look', async (work): Promise<NoHold | true | Refusal> => {
      const opened = work.file(here.artifact, here.branch)
      if (isRefusal(opened)) return opened
      const no = needs(opened.role, 'editor'), { held } = opened
      if (no !== undefined) return no
      const other = [...held.holds.values()].find((h) => h.connection !== here.id && held.file.clashes([{ writes: place, what: 'content' }], [{ uses: h.place, what: 'content' }]))
      if (other !== undefined) return { reason: 'locked', message: `${other.name} is typing in ${held.file.shownAt(other.place) ?? placesIn(other.place).at(-1) ?? 'this place'}`, by: other.person }
      const hold: Hold = { place, connection: here.id, person: here.who.person_id, name: here.who.person, colour: here.who.colour }
      work.later(() => {
        held.owned(opened.row.server_number)
        held.hold(id, hold)
        this.#holding(roomOf(here), hold, personOf(hold))
      })
      return Promise.resolve(true)
    })
    if (answer === true) return undefined
    return isRefusal(answer) ? { reason: answer.refused, message: answer.message } : answer
  }
  letGo(here: At, id: string): void {
    const room = roomOf(here), hold = this.#keeper.heldAt(room)?.letGo(id)
    if (hold !== undefined) this.#holding(room, hold, undefined)
  }
  left(connection: Connection, here: At | undefined): void {
    this.#every.delete(connection)
    if (here === undefined) return
    const name = roomOf(here), there = this.#rooms.get(name)
    if (there?.delete(connection) !== true) return
    if (there.size === 0) this.#rooms.delete(name)
    this.#left = [...this.#left, { at: this.world.now().getTime(), room: name, connection: here.id }]
    this.#tell(name, undefined)
  }

  accessChanged(organisation: string): void {
    for (const connection of this.#every) if (connection.here?.who.organisation_id === organisation) connection.unsure()
  }
  tick(): void { const now = this.world.now().getTime(); for (const left of this.#left) if (now - left.at >= afterLeaving) this.#drop(left) }
  async checkAll(): Promise<void> { await Promise.all([...this.#every].map((connection) => connection.check())) }
  close(): void { for (const connection of this.#every) connection.close('maintenance') }

  #drop(left: Left): void {
    this.#left = this.#left.filter((l) => l !== left)
    const held = this.#keeper.heldAt(left.room)
    for (const [id, hold] of held?.holds ?? []) if (hold.connection === left.connection) { held?.letGo(id); this.#holding(left.room, hold, undefined) }
  }
  #holding(room: string, hold: Hold, by: PersonHere | undefined): void {
    for (const connection of this.#in(room)) if (connection.here?.id !== hold.connection) connection.say({ kind: 'holding', place: hold.place, ...(by === undefined ? {} : { by }) })
  }
  #in(room: string): readonly Connection[] { return [...this.#rooms.get(room) ?? []] }
  #people(room: string): readonly PersonHere[] { return this.#in(room).flatMap((c) => c.person ?? []) }
  #tell(room: string, except: Connection | undefined): void {
    const people = this.#people(room)
    for (const connection of this.#in(room)) if (connection !== except) connection.say({ kind: 'people', people })
  }
}
const roomOf = (at: At): string => nameOfFile({ organisation: at.who.organisation_id, artifact: at.artifact, branch: at.branch })
const personOf = (hold: Hold): PersonHere => ({ id: hold.person, name: hold.name, colour: hold.colour, connection: hold.connection })
