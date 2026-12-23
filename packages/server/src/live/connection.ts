import {
  atLeast,
  contractVersion,
  FromBrowser,
  isRefusal,
  placeFrom,
  type Change,
  type FromServer,
  type PersonHere,
  type Refusal,
  type Role,
} from '@office/core'
import { jsonFrom } from '../access/json-from.ts'
import { limits } from '../access/limits.data.ts'
import type { Arrival } from '../access/right-to-change.ts'
import type { Opened } from '../artifacts/keeper.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import { freshId, type Holder } from '../store/together/transaction.ts'
import { HeardInTurn } from './heard-in-turn.ts'
import { personHere, type Here } from './here.ts'
import { saveLive } from './live-change.ts'
import type { Rooms } from './rooms.ts'
import type { Watcher } from './watcher.ts'

export const nowEvery = 2_000
export interface Line {
  readonly send: (text: string) => void
  readonly close: () => void
}

export class Connection {
  readonly #rooms: Rooms
  readonly #line: Line
  readonly #turns = new Map<string, number>()
  readonly #from: string
  readonly #since: number
  #key: string | undefined
  #isSilent = true
  #here: Here | undefined
  #entering: Promise<unknown> = Promise.resolve()
  #watcher: Watcher | undefined
  #role: Role | undefined
  #title = ''
  #revision = 0
  #place: string | undefined
  #unsure = 0
  #later: readonly (() => void)[] = []
  readonly #heard: HeardInTurn
  #closed = false
  constructor(rooms: Rooms, line: Line, from: string) {
    this.#rooms = rooms
    this.#line = line
    this.#from = from
    this.#since = rooms.now
    this.#heard = new HeardInTurn(rooms)
  }

  get here(): Here | undefined {
    return this.#closed ? undefined : this.#here
  }
  get organisation(): string | undefined {
    return this.here?.who.organisation_id ?? this.#watcher?.organisation
  }
  get holder(): Holder | undefined {
    return this.#closed || this.#key === undefined ? undefined : this.#rooms.holderOf(this.#key)
  }
  get silentFrom(): string | undefined {
    return this.#isSilent && !this.#closed ? this.#from : undefined
  }
  get person(): PersonHere | undefined {
    return this.#here === undefined ? undefined : personHere(this.#here, this.#place)
  }

  said(text: string): void {
    if (this.#closed) return
    this.#heard.said(
      (arrival) => this.#hear(text, arrival),
      () => {
        this.end()
      },
    )
  }
  settled(): Promise<void> {
    return this.#heard.settled()
  }
  tell(message: FromServer): void {
    if (this.#unsure === 0 && !this.#rooms.isDeaf()) {
      this.say(message)
      return
    }
    this.#afterAsking(() => {
      this.say(message)
    })
  }
  #afterAsking(go: () => void): void {
    this.#later = [...this.#later, go]
    if (this.#unsure === 0) this.unsure()
  }
  say(message: FromServer): void {
    if (!this.#closed) this.#line.send(JSON.stringify(message))
  }
  close(why: Extract<FromServer, { readonly kind: 'closed' }>['why'], tooLarge = false): void {
    this.say({ kind: 'closed', why, ...(tooLarge ? { tooLarge } : {}) })
    this.end()
  }
  end(lastHeard = this.#rooms.now): void {
    if (this.#closed) return
    this.#closed = true
    this.#line.close()
    this.#rooms.left(this, this.#here, lastHeard)
  }

  async #hear(text: string, arrival: Arrival): Promise<void> {
    if (this.#closed) return
    const read = FromBrowser.safeParse(jsonFrom(text))
    if (!read.success) {
      this.end()
      return
    }
    const message = read.data
    if (message.kind === 'hello' || message.kind === 'watch') {
      if (!this.#isSilent) return
      this.#isSilent = false
      await (message.kind === 'hello' ? this.#hello(message) : this.#watch(message.ticket))
      return
    }
    const here = this.#here
    if (here === undefined) {
      this.end()
      return
    }
    switch (message.kind) {
      case 'change':
        await this.#change(here, message, arrival)
        break
      case 'hold':
        await this.#hold(here, message.turn, message.place)
        break
      case 'release':
        this.#rooms.letGo(here, `${here.id}/${message.turn}`)
        break
      case 'here':
        this.#place = message.place.slice(0, 500)
        this.#rooms.tellPeople(here)
        break
    }
  }
  async #watch(ticket: string): Promise<void> {
    const key = await this.#take(ticket)
    if (key === undefined) {
      this.close('no_access')
      return
    }
    this.#watcher = this.#rooms.watcher(key, {
      began: () => {
        this.say({ kind: 'watching', nowEvery })
      },
      changed: (workspaces) => {
        this.say({ kind: 'files', workspaces })
      },
      ended: () => {
        this.close('no_access')
      },
    })
    await this.#watcher.look(this.#rooms.now)
  }
  async #take(ticket: string): Promise<string | undefined> {
    const key = await this.#rooms.tickets.take(ticket)
    if (this.#closed || key === undefined || this.#rooms.hasTooManyLines(key)) return undefined
    this.#key = key
    return key
  }
  async #hello(message: Extract<FromBrowser, { readonly kind: 'hello' }>): Promise<void> {
    const key = await this.#take(message.ticket)
    if (key === undefined) {
      this.close('no_access')
      return
    }
    const entering = this.#enter(key, message.id, message.draft ?? 'main', message.revision, message.connection)
    this.#entering = entering
    const no = await entering
    if (no !== undefined) this.#shut(no)
  }
  async #enter(
    key: string,
    artifact: string,
    branch: string,
    revision: number | undefined,
    before?: string,
  ): Promise<Refusal | undefined> {
    const answer = await this.#rooms.look(
      key,
      artifact,
      branch,
      (opened, who, missed) => {
        const id = before?.startsWith(`${who.session_id}:`) === true ? before : `${who.session_id}:${freshId('n')}`
        this.#rooms.takesOver(this, id)
        this.#here = { artifact, branch, key, who, id }
        this.#revision = revision ?? -1
        this.#welcome(opened, missed)
      },
      revision,
    )
    return isRefusal(answer) ? answer : undefined
  }
  sayNow(): void {
    if (this.#watcher !== undefined) this.say({ kind: 'now' })
    else if (this.#role !== undefined) this.say({ kind: 'now', revision: this.#revision })
  }
  tick(): void {
    if (this.#isSilent && this.#rooms.now - this.#since > limits.seconds.untilSomebodySaysHello * 1_000) {
      this.end()
      return
    }
    this.#carefully(this.#watcher?.tick(this.#rooms.now))
  }
  unsure(): void {
    if (this.#watcher !== undefined) {
      this.#carefully(this.#watcher.ask(this.#rooms.now))
      return
    }
    this.#unsure++
    this.#carefully(this.check(1))
  }
  #carefully(work: Promise<void> | undefined): void {
    work?.catch((error: unknown) => {
      const { report } = this.#rooms.world
      report(error)
      this.end()
    })
  }
  async check(sure = 0): Promise<void> {
    if (this.#watcher !== undefined) {
      await this.#watcher.ask(this.#rooms.now)
      return
    }
    await this.#entering
    const { here } = this
    if (here === undefined) {
      this.#unsure -= sure
      return
    }
    const no = await this.#rooms.look(
      here.key,
      here.artifact,
      here.branch,
      (opened, _who, missed) => {
        this.#unsure -= sure
        if (this.#unsure !== 0) return
        if (opened.role !== this.#role || opened.row.title !== this.#title)
          this.#welcome(
            opened,
            missed?.filter((c) => c.revision > this.#revision),
          )
        const later = this.#later
        this.#later = []
        for (const go of later) go()
        if (opened.held.revision !== this.#revision)
          this.#welcome(
            opened,
            missed?.filter((c) => c.revision > this.#revision),
          )
      },
      this.#revision,
    )
    if (isRefusal(no)) this.#shut(no)
  }
  #shut(no: Refusal): void {
    this.close(
      ['moved', 'again', 'took_too_long'].includes(no.refused)
        ? 'maintenance'
        : no.refused === 'deleted'
          ? 'deleted'
          : 'no_access',
      no.refused === 'too_large',
    )
  }
  #welcome(opened: Opened, missed: readonly Change[] | undefined): void {
    const { here } = this,
      { role, row, held } = opened
    if (here === undefined || role === undefined) return
    const isSame = held.revision === this.#revision,
      mine = isSame ? [] : missed?.map((c) => ({ ...c, recorded: held.file.changeFor(c.recorded, role) }))
    const shown = mine?.flatMap(({ recorded, ...c }) =>
      recorded === 'open it again' ? [] : [this.#shown(here, role, { ...c, recorded })],
    )
    const reload =
      shown === undefined || shown.length !== mine?.length || (this.#role !== undefined && this.#role !== role)
    this.#role = role
    this.#title = row.title
    this.#revision = held.revision
    this.say({
      kind: 'welcome',
      connection: here.id,
      revision: held.revision,
      role,
      title: row.title,
      generation: here.who.generation,
      people: this.#rooms.joined(this, opened),
      version: contractVersion,
      nowEvery,
      reload,
      ...(reload ? {} : { missed: shown }),
    })
    for (const hold of held.holds.values())
      if (hold.connection !== here.id) {
        const by = this.#rooms.personAt(opened, hold.connection)
        if (by !== undefined) this.say({ kind: 'holding', place: hold.place, by })
      }
  }
  #shown({ who }: Here, role: Role, change: Change): Change {
    const own = change.by === who.person_id && change.via === 'web' ? change : { ...change, changeId: '' }
    return atLeast(role, 'editor') ? own : { ...own, says: '', undoes: [] }
  }
  follows(change: Change, file: OpenFile): boolean {
    const place = this.#place,
      { here } = this
    if (place === undefined || here === undefined || here.id === change.session) return false
    this.#place = file.caretAfter(place, change.recorded)
    return this.#place !== place
  }
  heard(change: Change, file: OpenFile): void {
    const { here } = this,
      isOwn = here?.id === change.session
    if (here === undefined) return
    if (
      this.#unsure > 0 ||
      (this.#rooms.isDeaf() && !isOwn) ||
      (here.branch !== 'main' && here.who.person_id !== change.by)
    )
      this.#afterAsking(() => {
        this.#give(here, change, file)
      })
    else this.#give(here, change, file)
  }
  #give(here: Here, change: Change, file: OpenFile): void {
    const role = this.#role
    if (this.#closed || role === undefined || change.revision <= this.#revision) return
    if (change.revision !== this.#revision + 1) {
      this.unsure()
      return
    }
    const turn = change.session === here.id ? this.#turns.get(change.changeId) : undefined,
      recorded = file.changeFor(change.recorded, role)
    if (turn !== undefined) this.#turns.delete(change.changeId)
    if (recorded === 'open it again') {
      this.close('restored')
      return
    }
    this.#revision = change.revision
    this.say({
      kind: 'changed',
      change: this.#shown(here, role, { ...change, recorded }),
      ...(turn === undefined ? {} : { yours: turn }),
    })
  }
  async #change(
    here: Here,
    message: Extract<FromBrowser, { readonly kind: 'change' }>,
    arrival: Arrival,
  ): Promise<void> {
    this.#turns.set(message.changeId, message.turn)
    const answer = await this.#rooms.work(here.key, here.artifact, here.branch, 'save', (work) =>
      saveLive(work, { artifact: here.artifact, branch: here.branch, connection: here.id }, message, arrival),
    )
    if (isRefusal(answer)) {
      this.#turns.delete(message.changeId)
      if (['no_session', 'closed', 'not_found', 'again'].includes(answer.refused)) {
        this.#shut(answer)
        return
      }
      this.say({ kind: 'refused', turn: message.turn, refused: answer.refused, message: answer.message })
    } else if (answer.before) {
      this.#turns.delete(message.changeId)
      const role = this.#role ?? 'viewer',
        recorded = answer.file.changeFor(answer.change.recorded, role)
      if (recorded !== 'open it again')
        this.say({
          kind: 'changed',
          change: this.#shown(here, role, { ...answer.change, recorded }),
          yours: message.turn,
        })
    }
  }
  async #hold(here: Here, turn: number, text: string): Promise<void> {
    const answer = await this.#rooms.hold(here, `${here.id}/${turn}`, placeFrom(text))
    if (answer === undefined) {
      this.say({ kind: 'held', turn })
      return
    }
    this.say({
      kind: 'refused',
      turn,
      refused: answer.refused,
      message: answer.message,
      place: text,
      ...(answer.by === undefined ? {} : { by: answer.by }),
    })
  }
}
