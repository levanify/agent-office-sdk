import { contractVersion, LocalCopy, refuse, UserText, type ArtifactType, type Attempt, type Change, type FileHost, type FileKind, type FileView, type FromServer, type Lost, type PersonHere, type RawEdit, type Role } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { Comment, HasMargin, Source } from '@office/draw'
import { CatchUp } from './catch-up.ts'
import { EditContext } from './edit-context.ts'
import { report, type Failure } from './failure.ts'
import { Holds } from './holds.ts'
import { LiveLine, type LineState } from './live-line.ts'
import { OwnSteps } from './own-steps.ts'
import type { Snapshot, Wire } from './wire.ts'

export interface CitedPage { readonly id: string; readonly page: number | undefined }
export type Ended = 'no_access' | 'deleted' | 'unreadable'
export interface WorkView<Reader> extends FileView<Reader> {
  readonly kind: FileKind
  readonly line: LineState
  readonly ended: Ended | undefined
  readonly toAsk: readonly Lost[]
  readonly source: CitedPage | undefined
  readonly comments: readonly Comment[]
  readonly sources: readonly Source[]
  readonly addressOf: (anchor: string) => string | undefined
}
export interface WorkHost<Reader> extends FileHost<Reader> {
  readonly view: () => WorkView<Reader>
  readonly goTo: (place: string) => void
  readonly showSource: (source: CitedPage | undefined) => void
  readonly typeAgain: (lost: Lost) => Attempt | undefined
  readonly settled: () => Promise<void>
  readonly refresh: () => void
  readonly close: () => void
}
export interface FileParts<Reader, Writer extends Reader> {
  readonly type: ArtifactType<string, Reader, Writer>
  readonly wire: Wire
  readonly id: string
  readonly kind: FileKind
  readonly snapshot: Snapshot
  readonly me: PersonHere
  readonly serverDoes: ReadonlySet<string> | undefined
  readonly toReview: (address: string) => void
  readonly toApprove: (address: string | undefined, left: () => void, after?: () => void) => void
  readonly openFile: (id: string, place?: string) => void
  readonly othersChanged: () => void
  readonly placed: (place: string) => void
  readonly titled: (title: string) => void
}

const mostSeldom = 120
const uploaded = 'up_'

export class FileConnection<Reader extends HasMargin, Writer extends Reader> implements WorkHost<Reader> {
  readonly #parts: FileParts<Reader, Writer>
  readonly #wire: Wire
  readonly #life = new Lifetime()
  readonly #listeners = new Set<() => void>()
  readonly #copy: LocalCopy<Reader, Writer>
  readonly #context: EditContext
  readonly #line: LiveLine
  readonly #holds: Holds
  readonly #steps: OwnSteps
  readonly #catchUp: CatchUp
  #state: LineState = 'connecting'
  #ended: Ended | undefined
  #title: string
  #role: Role
  #people: readonly PersonHere[] = []
  #connection: string | undefined
  #lastConnection: string | undefined
  #lost: readonly Lost[] = []
  #notices: readonly { readonly id: string; readonly message: string }[] = []
  #noticed = 0
  #goTo: { readonly place: string; readonly turn: number } | undefined
  #source: CitedPage | undefined
  #place: string | undefined
  #placeSent: string | undefined
  #placing = false
  #whenSettled: readonly (() => void)[] = []
  #view: WorkView<Reader>

  constructor(parts: FileParts<Reader, Writer>) {
    this.#parts = parts
    this.#wire = parts.wire
    this.#title = parts.snapshot.title
    this.#role = parts.snapshot.role
    this.#copy = new LocalCopy(parts.type, parts.snapshot.bytes, parts.snapshot.revision)
    this.#context = new EditContext(parts.me.id, parts.me.name)
    this.#catchUp = new CatchUp(() => this.#wire.snapshot(parts.id), (failure) => { this.#failed(failure) }, (snapshot, saved, later) => { this.#reload(snapshot, saved, later) })
    this.#steps = new OwnSteps({
      settled: () => this.settled(), undo: (change) => this.#wire.calls.act('undo', { of: [change] }),
      tell: (message) => { this.#tell(message) }, toReview: parts.toReview, toApprove: parts.toApprove, changed: () => { this.#changed() },
    })
    this.#line = new LiveLine({
      door: parts.wire.door, life: this.#life, ticket: parts.wire.ticket,
      hello: (ticket) => ({ kind: 'hello', version: contractVersion, id: parts.id, revision: this.#copy.revision, ticket, ...(this.#lastConnection === undefined ? {} : { connection: this.#lastConnection }) }),
      heard: (message) => { this.#hear(message) },
      moved: (state) => { this.#moved(state) },
      failed: (failure) => { this.#failed(failure) },
      waitsForAnswer: () => this.#connection === undefined || this.#copy.waiting.length > 0 || this.#holds.unanswered,
    })
    this.#holds = new Holds((message) => { this.#line.send(message) }, () => this.#state === 'connected', (message) => { this.#tell(message) })
    this.#view = this.#look()
    this.#line.dial()
  }

  readonly subscribe = (listener: () => void): (() => void) => { this.#listeners.add(listener); return () => { this.#listeners.delete(listener) } }
  readonly view = (): WorkView<Reader> => this.#view
  readonly edit = (edits: readonly RawEdit[], says: string): Attempt | undefined => this.#change((changeId) => this.#copy.edit(edits, this.#context.fresh(), changeId, says), () => { void this.#throughServer(edits) })
  readonly typeAgain = (lost: Lost): Attempt | undefined => {
    const attempt = this.#change((changeId) => this.#copy.again(lost.edits, changeId, lost.says))
    if (attempt === undefined) this.forget(String(lost.turn))
    return attempt
  }
  readonly undo = (): Promise<void> => this.#steps.undo()
  readonly redo = (): Promise<void> => this.#steps.redo()
  readonly hold = (place: string): Promise<PersonHere | undefined> => this.#holds.hold(place)
  readonly release = (): void => { this.#holds.release() }
  readonly here = (place: string): void => {
    this.#place = place
    this.#parts.placed(this.#addressOf(place))
    if (this.#placing) return
    this.#placing = true
    this.#life.after(mostSeldom, () => { this.#placing = false; this.#sayPlace() })
  }
  readonly ask: FileHost<Reader>['ask'] = (action, input, reply) => this.#wire.calls.ask(action, input, reply)
  readonly sendFile: FileHost<Reader>['sendFile'] = (file) => this.#wire.sendFile(file)
  readonly canDo = (edit: string): boolean => this.#parts.serverDoes?.has(edit) ?? true
  readonly openFile = (id: string, place?: string): void => { if (id.startsWith(uploaded)) this.showSource({ id, page: this.#pageOf(id) }); else this.#parts.openFile(id, place) }
  readonly showSource = (source: CitedPage | undefined): void => { this.#source = source; this.#changed() }
  readonly goTo = (place: string): void => { this.#goTo = { place: this.#copy.reader.anchorFor(place) ?? place, turn: (this.#goTo?.turn ?? 0) + 1 }; this.#changed() }
  readonly forget = (id: string): void => {
    this.#lost = this.#lost.filter((lost) => String(lost.turn) !== id)
    this.#notices = this.#notices.filter((notice) => notice.id !== id)
    this.#changed()
  }
  readonly settled = (): Promise<void> => this.#copy.waiting.length === 0 || !this.#life.open ? Promise.resolve() : new Promise((go) => { this.#whenSettled = [...this.#whenSettled, go] })
  readonly refresh = (): void => { if (this.#ended === undefined) this.#line.dial() }
  readonly close = (): void => {
    this.#holds.release()
    this.#holds.lineLost()
    this.#catchUp.stop()
    this.#life.close()
    this.#listeners.clear()
    this.#letGo()
  }

  #addressOf(place: string): string {
    const parts = place.split('/')
    for (let of = parts.length; of > 0; of--) {
      const address = this.#copy.reader.addressOf(UserText.parse(parts.slice(0, of).join('/')))
      if (address !== undefined) return address
    }
    return place
  }
  #pageOf(upload: string): number | undefined {
    const cited = this.#copy.reader.margin.sources.filter((source) => source.upload === upload), here = cited.find((source) => source.at === this.#place)
    return (here ?? cited.find((source) => source.page !== undefined))?.page
  }
  #change(make: (changeId: string) => ReturnType<LocalCopy<Reader, Writer>['again']>, otherwise?: () => void): Attempt | undefined {
    if (this.#ended !== undefined) return { index: 0, refusal: refuse('not_allowed', 'This file is closed') }
    if (this.#role === 'viewer') return { index: 0, refusal: refuse('not_allowed', 'You can look at this file, and not change it') }
    const made = make(this.#wire.calls.freshChangeId())
    if ('refusal' in made) {
      if (otherwise === undefined || !this.#context.lacked) return made
      otherwise()
      return undefined
    }
    this.#steps.sent(made.changeId)
    this.#catchUp.sent(made.turn)
    this.#send(made)
    this.#changed()
    return undefined
  }
  #send(waiting: LocalCopy<Reader, Writer>['waiting'][number]): void {
    this.#line.send({ kind: 'change', turn: waiting.turn, baseRevision: waiting.base, changeId: waiting.changeId, edits: waiting.recorded.edits, says: waiting.says })
  }
  async #throughServer(edits: readonly RawEdit[]): Promise<void> {
    const { calls } = this.#wire, { id } = this.#parts
    await this.settled()
    const changeId = calls.freshChangeId()
    this.#steps.sent(changeId)
    await calls.act('fetch', { id, what: 'outline', limit: 1 }).then(({ request, seen, revision }) => calls.act('edit', { id, changeId, request, seen: [seen], baseRevision: revision, edits: [...edits] })).then((reply) => {
      if (reply.status === 'done' && reply.change !== undefined) this.#steps.saved(changeId, reply.change); else this.#parts.toApprove(reply.approvalUrl, () => { this.#steps.lost(changeId); this.#changed() })
      this.#changed()
    }).catch((error: unknown) => {
      this.#steps.lost(changeId)
      report(error, (failure) => { this.#tell(failure.message) })
    })
  }

  #hear(message: FromServer): void {
    switch (message.kind) {
      case 'welcome': this.#welcome(message); break
      case 'changed': this.#take(message.change); break
      case 'refused': this.#refused(message); break
      case 'held': this.#holds.granted(message.turn); break
      case 'holding': this.#holds.holding(message.place, message.by?.connection === this.#connection ? undefined : message.by); break
      case 'people': this.#people = message.people; break
      case 'closed': this.#closed(message.why); break
      case 'watching': case 'files': return
    }
    this.#changed()
  }
  #welcome(message: Extract<FromServer, { readonly kind: 'welcome' }>): void {
    this.#connection = message.connection
    this.#lastConnection = message.connection
    this.#title = message.title
    this.#parts.titled(message.title)
    this.#role = message.role
    this.#people = message.people
    this.#wire.calls.heardGeneration(message.generation)
    const behind = message.reload || (message.missed === undefined && message.revision !== this.#copy.revision)
    if (behind) this.#catchUp.begin(this.#copy.waiting.map((w) => w.turn))
    else for (const change of message.missed ?? []) this.#take(change)
    this.#state = 'connected'
    this.#line.welcomed()
    for (const waiting of this.#copy.waiting) this.#send(waiting)
    this.#holds.lineBack()
    this.#placeSent = undefined
    this.#sayPlace()
    this.#catchUp.look()
  }
  #take(change: Change): void {
    this.#steps.saved(change.changeId, change.id)
    if (this.#catchUp.running) { this.#catchUp.heard(change, this.#copy.waiting.find((w) => w.changeId === change.changeId)?.turn); return }
    if (change.revision > this.#copy.revision + 1) { this.#line.dial(); return }
    if (change.revision > this.#copy.revision) { this.#add(this.#copy.take(change)); if (change.by !== this.#parts.me.id || change.via !== 'web') this.#parts.othersChanged() }
    else if (this.#copy.waiting.some((w) => w.changeId === change.changeId)) this.#drop(change.changeId)
  }
  #drop(changeId: string): void {
    const mine = this.#copy.waiting.find((w) => w.changeId === changeId)
    if (mine !== undefined) this.#add(this.#copy.refused(mine.turn, { refused: 'deleted', message: '' }).slice(1))
  }
  #refused(message: Extract<FromServer, { readonly kind: 'refused' }>): void {
    const person = this.#people.find((p) => p.id === message.by || p.connection === message.by || p.name === message.by)
    if (this.#holds.refused(message.turn, person ?? { id: message.by ?? '', name: message.by ?? 'Someone else', colour: '#6b7280', connection: '' }, message.message)) return
    this.#add(this.#copy.refused(message.turn, { refused: message.refused, message: message.message }))
    this.#catchUp.answered(message.turn)
  }
  #reload(snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]): void {
    this.#add(this.#copy.reload(snapshot.bytes, snapshot.revision, saved))
    for (const change of later) this.#take(change)
    this.#changed()
  }
  #closed(why: Extract<FromServer, { readonly kind: 'closed' }>['why']): void {
    if (why === 'maintenance' || why === 'moved') { this.#holds.lineLost(); this.#line.closedBy(why) } else if (why === 'restored') this.#line.dial()
    else if (why === 'deleted') this.#end(why)
    else this.#wire.ticket().then(() => { this.#end(why); this.#changed() }).catch((error: unknown) => { report(error, (failure) => { this.#failed(failure) }) })
  }
  #end(why: Ended): void {
    this.#ended = why
    this.#holds.lineLost()
    this.#catchUp.stop()
    this.#life.close()
    this.#letGo()
  }
  #failed(failure: Failure): void {
    if (failure.reason === 'offline' || failure.reason === 'maintenance' || failure.reason === 'server') { this.#moved('offline'); this.#line.dial(); return }
    if (failure.reason === 'signed_out') { this.#moved('offline'); return }
    this.#end(failure.reason === 'unreadable' ? 'unreadable' : 'no_access')
    this.#changed()
  }
  #moved(state: LineState): void {
    this.#state = state
    if (state !== 'connected') { this.#connection = undefined; this.#people = []; this.#holds.lineLost(); this.#catchUp.stop() }
    this.#changed()
  }
  #sayPlace(): void {
    if (this.#place === undefined || this.#place === this.#placeSent || this.#state !== 'connected') return
    this.#placeSent = this.#place
    this.#line.send({ kind: 'here', place: this.#place })
  }
  #add(lost: readonly Lost[]): void { if (lost.length > 0) this.#lost = [...this.#lost, ...lost] }
  #tell(message: string): void { this.#notices = [...this.#notices, { id: `notice-${++this.#noticed}`, message }]; this.#changed() }
  #letGo(): void { const go = this.#whenSettled; this.#whenSettled = []; for (const each of go) each() }
  #changed(): void {
    if (this.#copy.waiting.length === 0) this.#letGo()
    this.#view = this.#look()
    for (const listener of this.#listeners) listener()
  }
  #look(): WorkView<Reader> {
    const { reader } = this.#copy, waiting = this.#copy.waiting.length, connected = this.#state === 'connected', may = this.#role !== 'viewer' && this.#ended === undefined && connected
    return {
      id: this.#parts.id, kind: this.#parts.kind, reader, comments: reader.margin.comments, sources: reader.margin.sources, addressOf: (anchor) => reader.addressOf(UserText.parse(anchor)), version: this.#copy.version, revision: this.#copy.revision, title: this.#title, role: this.#role,
      me: this.#people.find((p) => p.connection === this.#connection) ?? this.#parts.me, people: this.#people.filter((p) => p.connection !== this.#connection),
      held: this.#holds.others, waiting, connected, line: this.#state, ended: this.#ended, canUndo: may && this.#steps.canUndo, canRedo: may && this.#steps.canRedo,
      lost: [], toAsk: this.#lost, source: this.#source, notices: this.#notices, goTo: this.#goTo,
    }
  }
}
