import { atLeast, FromBrowser, isRefusal, placeFrom, type Change, type FromServer, type PersonHere, type Refusal, type Role } from '@office/core'
import { z } from 'zod'
import type { Opened } from '../artifacts/keeper.ts'
import type { OpenFile } from '../artifacts/open-file.ts'
import type { Entered } from '../store/together/transaction.ts'
import { saveLive } from './live-change.ts'
import type { Rooms } from './rooms.ts'

export interface Line { readonly send: (text: string) => void; readonly close: () => void }
interface Here { readonly artifact: string; readonly branch: string; readonly key: string; readonly who: Entered; readonly id: string }
const Json = z.unknown()
const mostMissed = 500

export class Connection {
  readonly #rooms: Rooms
  readonly #line: Line
  readonly #turns = new Map<string, number>()
  #here: Here | undefined
  #role: Role | undefined
  #title = ''
  #revision = 0
  #place: string | undefined
  #unsure = 0
  #queue: Promise<void> = Promise.resolve()
  #waiting = 0
  #closed = false
  constructor(rooms: Rooms, line: Line) { this.#rooms = rooms; this.#line = line }

  get here(): Here | undefined { return this.#closed ? undefined : this.#here }
  get person(): PersonHere | undefined { const h = this.#here; return h === undefined ? undefined : { id: h.who.person_id, name: h.who.person, colour: h.who.colour, connection: h.id, ...(this.#place === undefined ? {} : { place: this.#place }) } }

  said(text: string): void {
    if (this.#closed) return
    if (++this.#waiting > 300) { this.end(); return }
    const { report, licence } = this.#rooms.world, ended = licence?.refusal()
    this.#queue = this.#queue.then(() => this.#hear(text, ended)).catch((error: unknown) => { report(error); this.end() }).finally(() => { this.#waiting-- })
  }
  settled(): Promise<void> { return this.#queue }
  say(message: FromServer): void { if (!this.#closed) this.#line.send(JSON.stringify(message)) }
  close(why: Extract<FromServer, { readonly kind: 'closed' }>['why']): void { this.say({ kind: 'closed', why }); this.end() }
  end(): void {
    if (this.#closed) return
    this.#closed = true
    this.#line.close()
    this.#rooms.left(this, this.#here)
  }

  async #hear(text: string, ended: Refusal | undefined): Promise<void> {
    if (this.#closed) return
    const read = FromBrowser.safeParse(readText(text))
    if (!read.success) { this.end(); return }
    const message = read.data
    if (message.kind === 'hello') { await this.#hello(message); return }
    const here = this.#here
    if (here === undefined) { this.end(); return }
    switch (message.kind) {
      case 'change': await this.#change(here, message, ended); break
      case 'hold': await this.#hold(here, message.turn, message.place); break
      case 'release': this.#rooms.letGo(here, `${here.id}/${message.turn}`); break
      case 'here': this.#place = message.place.slice(0, 500); this.#rooms.tellPeople(here); break
    }
  }
  async #hello(message: Extract<FromBrowser, { readonly kind: 'hello' }>): Promise<void> {
    const key = this.#here === undefined ? this.#rooms.tickets.take(message.ticket, this.#rooms.world.now().getTime()) : undefined
    if (key === undefined) { this.close('no_access'); return }
    const no = await this.enter(key, message.artifact, message.draft ?? 'main', message.revision)
    if (no !== undefined) this.#shut(no)
  }
  async enter(key: string, artifact: string, branch: string, revision: number | undefined): Promise<Refusal | undefined> {
    const answer = await this.#rooms.look(key, artifact, branch, (opened, who, missed) => {
      this.#here = { artifact, branch, key, who, id: `${who.session_id}:${this.#rooms.nextNumber()}` }
      this.#revision = revision ?? -1
      this.#welcome(opened, missed)
    }, revision)
    return isRefusal(answer) ? answer : undefined
  }
  unsure(): void {
    this.#unsure++
    this.check(1).catch((error: unknown) => { const { report } = this.#rooms.world; report(error); this.end() })
  }
  async check(sure = 0): Promise<void> {
    const { here } = this
    if (here === undefined) return
    const no = await this.#rooms.look(here.key, here.artifact, here.branch, (opened, _who, missed) => {
      this.#unsure -= sure
      if (this.#unsure === 0 && (opened.role !== this.#role || opened.row.title !== this.#title || opened.held.revision !== this.#revision)) this.#welcome(opened, missed?.filter((c) => c.revision > this.#revision))
    }, this.#revision)
    if (isRefusal(no)) this.#shut(no)
  }
  #shut(no: Refusal): void { this.close(no.refused === 'moved' || no.refused === 'again' ? 'maintenance' : no.refused === 'deleted' ? 'deleted' : 'no_access') }
  #welcome(opened: Opened, missed: readonly Change[] | undefined): void {
    const { here } = this, { role, row, held } = opened
    if (here === undefined || role === undefined) return
    const isSame = held.revision === this.#revision, mine = isSame ? [] : missed?.map((c) => ({ ...c, recorded: held.file.changeFor(c.recorded, role) }))
    const shown = role === 'viewer' || role === 'commenter' || (mine?.length ?? 0) > mostMissed ? (isSame ? [] : undefined) : mine?.flatMap(({ recorded, ...c }) => (recorded === 'open it again' ? [] : [{ ...c, recorded }]))
    const reload = shown === undefined || shown.length !== mine?.length || (this.#role !== undefined && this.#role !== role)
    this.#role = role
    this.#title = row.title
    this.#revision = held.revision
    this.say({ kind: 'welcome', connection: here.id, revision: held.revision, role, title: row.title, generation: here.who.generation, people: this.#rooms.joined(this, opened), reload, ...(reload ? {} : { missed: shown }) })
    for (const hold of held.holds.values()) if (hold.connection !== here.id) { const by = this.#rooms.personAt(opened, hold.connection); if (by !== undefined) this.say({ kind: 'holding', place: hold.place, by }) }
  }
  heard(change: Change, file: OpenFile): void {
    const role = this.#role
    if (this.#unsure > 0 || role === undefined || change.revision <= this.#revision) return
    if (this.#here?.branch !== 'main' && this.#here?.who.person_id !== change.by) { this.unsure(); return }
    const turn = this.#turns.get(change.changeId), recorded = file.changeFor(change.recorded, role)
    this.#turns.delete(change.changeId)
    if (recorded === 'open it again') { this.close('restored'); return }
    this.#revision = change.revision
    this.say({ kind: 'changed', change: shownTo(role, { ...change, recorded }), ...(turn === undefined ? {} : { yours: turn }) })
  }
  async #change(here: Here, message: Extract<FromBrowser, { readonly kind: 'change' }>, ended: Refusal | undefined): Promise<void> {
    this.#turns.set(message.changeId, message.turn)
    const answer = await this.#rooms.work(here.key, here.artifact, here.branch, 'save', (work) => saveLive(work, { artifact: here.artifact, branch: here.branch, connection: here.id }, message, ended))
    if (isRefusal(answer)) {
      this.#turns.delete(message.changeId)
      if (answer.refused === 'no_session' || answer.refused === 'not_found') { this.close('no_access'); return }
      this.say({ kind: 'refused', turn: message.turn, reason: answer.refused, message: answer.message })
    } else if (answer.before) {
      this.#turns.delete(message.changeId)
      const role = this.#role ?? 'viewer', recorded = answer.file.changeFor(answer.change.recorded, role)
      if (recorded !== 'open it again') this.say({ kind: 'changed', change: shownTo(role, { ...answer.change, recorded }), yours: message.turn })
    }
  }
  async #hold(here: Here, turn: number, text: string): Promise<void> {
    const answer = await this.#rooms.hold(here, `${here.id}/${turn}`, placeFrom(text))
    if (answer === undefined) { this.say({ kind: 'held', turn }); return }
    this.say({ kind: 'refused', turn, reason: answer.reason, message: answer.message, place: text, ...(answer.by === undefined ? {} : { by: answer.by }) })
  }
}
const shownTo = (role: Role, change: Change): Change => (atLeast(role, 'editor') ? change : { ...change, says: '', undoes: [] })
function readText(text: string): unknown { try { return Json.parse(JSON.parse(text)) } catch (error) { throw new Error('A browser sent something that is not JSON', { cause: error }) } }
