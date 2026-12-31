import { Going, aside } from '../store/together/going.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { atLeast, isRefusal, placesIn, refuse, type Place, type PersonHere, type Refusal } from '@office/core'
import { Effect, Schema } from 'effect'
import { limits } from '../access/limits.data.ts'
import type { Pace } from '../access/pace.ts'
import { SingleUse } from '../access/single-use.ts'
import { mayOpenDraft, needs, notThere } from '../access/roles.ts'
import { whyShut } from '../access/why-shut.ts'
import { claim, freshen } from '../artifacts/save.ts'
import { nameOfFile, type FileKey, type Hold } from '../artifacts/held.ts'
import type { How, Keeper, Opened, Opener, Saved, Work, World } from '../artifacts/keeper.ts'
import { artifact as artifacts } from '../store/artifact.ts'
import { draft } from '../store/draft.ts'
import { request } from '../store/request.ts'
import { freshId, type Database, type Entered, type Holder } from '../store/together/transaction.ts'
import type { Change } from '@office/core'
import { Connection, type Line } from './connection.ts'
import type { Here } from './here.ts'
import { SharedSelections } from './shared-selections.ts'
import { Watcher, type Told } from './watcher.ts'

export interface NoHold {
  readonly refused: string
  readonly message: string
  readonly by?: string
}
type Then = (opened: Opened, who: Entered, missed: readonly Change[] | undefined) => void
interface Ended {
  readonly key: FileKey
  readonly hold: string
}
interface Left {
  readonly at: number
  readonly room: string
  readonly connection: string
  readonly person: string
}
const ticketLasts = 60,
  afterLeaving = 9_000,
  mostMissed = 500

export class Rooms {
  readonly selections = new SharedSelections(
    () => this.now,
    (room) => this.#people(room),
    (room) => this.#tell(room, undefined),
  )
  readonly tickets: SingleUse<string>
  readonly #keeper: Keeper
  readonly #database: Database
  readonly #rooms = new Map<string, Set<Connection>>()
  readonly #every = new Set<Connection>()
  #left: readonly Left[] = []
  #ended: readonly Ended[] = []
  readonly #telling = new Going<void, Trouble>()
  #number = 0
  readonly pace: Pace
  readonly isDeaf: () => boolean
  constructor(keeper: Keeper, database: Database, pace: Pace, isDeaf: () => boolean) {
    this.isDeaf = isDeaf
    this.#keeper = keeper
    this.#database = database
    this.pace = pace
    this.tickets = new SingleUse(database, 'live ticket', ticketLasts, Schema.String)
  }

  get world(): World {
    return this.#keeper.world
  }
  get now(): number {
    return this.#keeper.world.now().getTime()
  }
  get connections(): number {
    return this.#every.size
  }
  silentFrom(address: string): number {
    return [...this.#every].filter((c) => c.silentFrom === address).length
  }
  hasTooManyLines(key: string): boolean {
    const its = this.#database.holderOf(key)
    return (
      its !== undefined &&
      [...this.#every].filter((c) => c.holder?.person === its.person && c.holder.organisation === its.organisation)
        .length >= limits.atOnce.linesOfOnePerson
    )
  }
  holderOf(key: string): Holder | undefined {
    return this.#database.holderOf(key)
  }
  nextNumber(): number {
    return ++this.#number
  }
  connect(line: Line, from = ''): Connection {
    const connection = new Connection(this, line, from)
    this.#every.add(connection)
    return connection
  }
  saved({ key, change, held }: Saved): void {
    const room = nameOfFile(key),
      there = this.#in(room),
      selections = this.selections.refresh(room, held.file, change),
      carets = there.map((connection) => connection.follows(change, held.file)).includes(true)
    for (const connection of there) connection.heard(change, held.file)
    if (selections || carets) this.#tell(room, undefined)
  }
  watcher(key: string, told: Told): Watcher {
    return new Watcher(this.#database, key, told)
  }
  isOpen(name: string): boolean {
    return this.#rooms.has(name)
  }

  work<T>(
    key: string,
    artifact: string,
    branch: string,
    how: How,
    run: (work: Work) => Effect.Effect<T | Refusal, Trouble>,
  ): Effect.Effect<T | Refusal, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const open: Opener = (go) =>
        this.#database.as(key, (tx, who) => go(tx, { organisation: who.organisation_id, who }))
      const ifMayOpen = (work: Work): Effect.Effect<T | Refusal, Trouble> =>
        Effect.gen(function* () {
          const main = branch === 'main' ? undefined : yield* work.file(artifact, branch)
          return (
            (isRefusal(main)
              ? main
              : main === undefined
                ? undefined
                : mayOpenDraft(yield* work.tx.one(draft.one, { id: branch }), main)) ?? (yield* run(work))
          )
        })
      try {
        return yield* this.#keeper.work(open, [{ artifact, branch, how }], ifMayOpen)
      } catch (error) {
        const shut = whyShut(error, new Date())
        if (shut === undefined) throw error
        return shut
      }
    })
  }
  look(
    key: string,
    artifact: string,
    branch: string,
    then: Then,
    revision: number | undefined,
  ): Effect.Effect<true | Refusal, Trouble> {
    return this.work(key, artifact, branch, 'look', (work) =>
      Effect.gen({ self: this }, function* () {
        const { who } = work.asking,
          opened = yield* work.file(artifact, branch)
        if (isRefusal(opened)) return opened
        if (who === undefined || opened.role === undefined) return notThere()
        if (opened.row.gone) return refuse('deleted', 'This file is in the bin')
        if (
          (yield* work.tx.tell(artifacts.renew, {
            id: artifact,
            server: this.world.server,
            lease: this.world.leaseSeconds,
          })) === 0
        )
          return refuse('moved', 'Another server has this file open just now')
        if (branch === 'main' && !who.only_reads) {
          yield* freshen(work, opened, () =>
            Effect.gen(function* () {
              const id = freshId('q')
              yield* work.tx.tell(request.add, { id })
              return { via: 'system', connection: who.session_id, request: id, changeId: '' }
            }),
          )
        }
        const { held } = opened,
          known =
            revision !== undefined &&
            revision >= Math.max(0, held.revision - mostMissed) &&
            revision <= held.revision &&
            atLeast(opened.role, 'editor')
        if (known) yield* work.reach(held, revision)
        work.later(() => {
          then(opened, who, known ? held.after(revision) : undefined)
        })
        return true
      }),
    )
  }
  joined(connection: Connection, opened: Opened): readonly PersonHere[] {
    const { here } = connection,
      name = nameOfFile(opened.held.key),
      there = this.#rooms.get(name) ?? new Set<Connection>()
    if (here === undefined) return []
    this.#rooms.set(name, there)
    const isNew = !there.has(connection)
    there.add(connection)
    if (isNew) {
      for (const left of this.#left) if (left.room === name && left.person === here.who.person_id) this.#drop(left)
      this.#tell(name, connection)
    }
    return this.#people(name)
  }
  personAt(opened: Opened, connection: string): PersonHere | undefined {
    const held = [...opened.held.holds.values()].find((h) => h.connection === connection)
    return (
      this.#people(nameOfFile(opened.held.key)).find((p) => p.connection === connection) ??
      (held === undefined ? undefined : personOf(held))
    )
  }
  tellPeople(here: Here): void {
    this.#tell(roomOf(here), undefined)
  }

  hold(here: Here, id: string, place: Place): Effect.Effect<NoHold | undefined, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const answer = yield* this.work(
        here.key,
        here.artifact,
        here.branch,
        'look',
        (work): Effect.Effect<NoHold | true | Refusal, Trouble> =>
          Effect.gen({ self: this }, function* () {
            const opened = yield* work.file(here.artifact, here.branch)
            if (isRefusal(opened)) return opened
            const no = needs(opened.role, 'editor'),
              { held } = opened
            if (no !== undefined) return no
            const taken = yield* claim(work, opened)
            if (taken !== undefined) return taken
            const other = [...held.holds.values()].find(
              (h) =>
                h.connection !== here.id &&
                held.file.clashes([{ writes: place, what: 'content' }], [{ uses: h.place, what: 'content' }]),
            )
            if (other !== undefined)
              return {
                refused: 'locked',
                message: `${other.name} is typing in ${held.file.shownAt(other.place) ?? placesIn(other.place).at(-1) ?? 'this place'}`,
                by: other.person,
              }
            const hold: Hold = {
              place,
              connection: here.id,
              person: here.who.person_id,
              name: here.who.person,
              colour: here.who.colour,
            }
            const kept = yield* work.tx.tell(artifacts.typing, {
              id: here.artifact,
              server: this.world.server,
              hold: id,
              typing: JSON.stringify({ ...hold, branch: here.branch }),
            })
            if (kept === 0) return refuse('moved', 'Another server has this file open just now')
            work.later(() => {
              held.hold(id, hold)
              this.#holding(roomOf(here), hold, personOf(hold))
            })
            return true
          }),
      )
      if (answer === true) return undefined
      return isRefusal(answer) ? { refused: answer.refused, message: answer.message } : answer
    })
  }
  takesOver(connection: Connection, id: string): void {
    for (const before of this.#every) if (before !== connection && before.here?.id === id) before.end()
  }
  letGo(here: Here, id: string): void {
    this.#letGo(roomOf(here), id)
  }
  left(connection: Connection, here: Here | undefined, at: number): void {
    this.#every.delete(connection)
    if (here === undefined) return
    const name = roomOf(here),
      there = this.#rooms.get(name)
    if (there?.delete(connection) !== true) return
    if (there.size === 0) this.#rooms.delete(name)
    this.selections.disconnected(
      name,
      here.id,
      here.who.session_id,
      [...there].some((c) => c.here?.who.session_id === here.who.session_id),
    )
    this.#left = [...this.#left, { at, room: name, connection: here.id, person: here.who.person_id }]
    this.#tell(name, undefined)
  }

  accessChanged(organisation: string): void {
    this.selections.forget(organisation)
    for (const connection of this.#every) if (connection.organisation === organisation) connection.unsure()
  }
  savedElsewhere(file: string): Effect.Effect<void, Trouble> {
    return Effect.gen({ self: this }, function* () {
      for (const { here } of this.#in(file))
        if (
          here !== undefined &&
          !isRefusal(yield* this.work(here.key, here.artifact, here.branch, 'look', () => Effect.succeed(true)))
        )
          return
    })
  }
  askAll(): void {
    for (const connection of this.#every) connection.unsure()
  }
  tick(): void {
    this.selections.expire()
    const { now } = this
    for (const left of this.#left) if (now - left.at >= afterLeaving) this.#drop(left)
    for (const connection of this.#every) connection.tick()
  }
  sayNow(): void {
    for (const connection of this.#every) connection.sayNow()
  }
  checkAll(): Effect.Effect<void, Trouble> {
    return Effect.gen({ self: this }, function* () {
      yield* Effect.all(
        [...this.#every].map((connection) => connection.check()),
        { concurrency: 'unbounded' },
      )
    })
  }
  close(): void {
    for (const connection of this.#every) connection.close({ why: 'maintenance' })
  }

  #drop(left: Left): void {
    this.#left = this.#left.filter((l) => l !== left)
    const held = this.#keeper.heldAt(left.room)
    for (const [id, hold] of held?.holds ?? []) if (hold.connection === left.connection) this.#letGo(left.room, id)
  }
  #letGo(room: string, id: string): void {
    const held = this.#keeper.heldAt(room),
      hold = held?.letGo(id)
    if (held === undefined || hold === undefined) return
    this.#holding(room, hold, undefined)
    this.#ended = [...this.#ended, { key: held.key, hold: id }]
    aside(this.world.report, this.tellTyping())
  }
  tellTyping(): Effect.Effect<void, Trouble> {
    return this.#telling.join('all', this.#tellEnded())
  }
  #tellEnded(): Effect.Effect<void, Trouble> {
    return Effect.gen({ self: this }, function* () {
      for (;;) {
        const [first] = this.#ended
        if (first === undefined) return
        const { key } = first,
          its = this.#ended.filter((e) => e.key.organisation === key.organisation && e.key.artifact === key.artifact)
        yield* this.#database.stoppedTyping(
          key.organisation,
          key.artifact,
          its.map((e) => e.hold),
        )
        this.#ended = this.#ended.filter((e) => !its.includes(e))
      }
    })
  }
  #holding(room: string, hold: Hold, by: PersonHere | undefined): void {
    for (const connection of this.#in(room))
      if (connection.here?.id !== hold.connection)
        connection.tell({ kind: 'holding', place: hold.place, ...(by === undefined ? {} : { by }) })
  }
  #in(room: string): readonly Connection[] {
    return [...(this.#rooms.get(room) ?? [])]
  }
  #people(room: string): readonly PersonHere[] {
    return [...this.#in(room).flatMap((c) => c.person ?? []), ...this.selections.people(room)]
  }
  #tell(room: string, except: Connection | undefined): void {
    const people = this.#people(room)
    for (const connection of this.#in(room)) if (connection !== except) connection.tell({ kind: 'people', people })
  }
}
const roomOf = (at: Here): string =>
  nameOfFile({ organisation: at.who.organisation_id, artifact: at.artifact, branch: at.branch })
const personOf = (hold: Hold): PersonHere => ({
  id: hold.person,
  name: hold.name,
  colour: hold.colour,
  connection: hold.connection,
})
