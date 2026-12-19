import { atLeast, contractVersion, LocalCopy, refuse, UserText, type ArtifactType, type Attempt, type Change, type Draft, type Drafting, type FileHost, type FileKind, type FileView, type FromServer, type Lost, type PersonHere, type RawEdit, type Role } from '@office/core'
import { Drafts, Lifetime, type Kept } from '@office/draw/editor'
import type { Comment, HasMargin, Source } from '@office/draw'
import { CatchUp } from './catch-up.ts'
import { EditContext } from './edit-context.ts'
import { isPassing, report, type Failure } from './failure.ts'
import { Holds } from './holds.ts'
import { LiveLine, type LineState } from './live-line.ts'
import { OwnSteps } from './own-steps.ts'
import { ServerWork } from './server-work.ts'
import { standing, type Finished } from './standing.ts'
import type { Snapshot, Wire } from './wire.ts'

export interface CitedPage { readonly id: string; readonly page: number | undefined }
export type Ended = 'checking' | 'no_access' | 'deleted' | 'unreadable'
export interface WorkView<Reader> extends FileView<Reader> {
  readonly kind: FileKind
  readonly line: LineState
  readonly ended: Ended | undefined
  readonly hasRole: Role
  readonly signed: boolean
  readonly uploaded: boolean
  readonly toAsk: readonly Lost[]
  readonly kept: readonly Kept[]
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
  readonly finish: () => Promise<Finished>
  readonly forgetKept: () => void
  readonly endSignature: () => Promise<void>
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
  readonly toApprove: (address: string | undefined, left: () => void) => void
  readonly openFile: (id: string, place?: string) => void
  readonly othersChanged: () => void
  readonly placed: (place: string) => void
  readonly titled: (title: string) => void
  readonly mayLess: (kept: readonly Kept[]) => void
  readonly endedFor: () => void
  readonly onlyReads: () => boolean
  readonly stopped: () => void
  readonly kept: readonly Kept[]
}

const mostSeldom = 120
const longestDoubt = 1_500
const uploaded = 'up_'
const pageIn = (place: string | undefined): number | undefined => { const [, page] = /^page (\d+)$/.exec(place ?? '') ?? []; return page === undefined ? undefined : Number(page) }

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
  readonly #drafts: Drafts
  readonly #work: ServerWork
  #state: LineState = 'connecting'
  #ended: Exclude<Ended, 'checking'> | undefined
  #isHidden = false
  #doubt: object | undefined
  #title: string
  #role: Role
  #isSigned: boolean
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
  #placeAt: string | undefined
  #placing = false
  #sending = 0
  #kept: readonly Kept[]
  #whenFinished: readonly ((end: Finished) => void)[] = []
  #view: WorkView<Reader>

  constructor(parts: FileParts<Reader, Writer>) {
    this.#parts = parts
    this.#wire = parts.wire
    this.#title = parts.snapshot.title
    this.#role = parts.snapshot.role
    this.#isSigned = parts.snapshot.signed
    this.#kept = parts.kept
    this.#copy = new LocalCopy(parts.type, parts.snapshot.bytes, parts.snapshot.revision)
    this.#context = new EditContext(parts.me.id, parts.me.name)
    this.#catchUp = new CatchUp(() => this.#wire.snapshot(parts.id), (failure) => { this.#failed(failure) }, (snapshot, saved, later) => { this.#reload(snapshot, saved, later) })
    this.#steps = new OwnSteps({
      undo: (change) => this.#wire.calls.act('undo', { of: [change] }, this.#lastConnection),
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
    this.#holds = new Holds({ send: (message) => { this.#line.send(message) }, online: () => this.#line.isWelcome, taken: (place, why) => { this.#drafts.heldBy(place, why) } })
    this.#drafts = new Drafts({
      revision: () => this.#copy.revision, hold: (place) => { this.#holds.hold(place) }, letGo: (place) => { this.#holds.letGo(place) },
      send: (edits, says, since) => this.#make(edits, says, since), changed: () => { this.#changed() },
    })
    this.#work = new ServerWork({
      calls: parts.wire.calls, id: parts.id, connection: () => this.#lastConnection, online: () => this.#state === 'connected',
      done: (changeId, reply) => {
        if (reply.status === 'done' && reply.change !== undefined) this.#steps.saved(changeId, reply.change)
        else parts.toApprove(reply.approvalUrl, () => { this.#steps.lost(changeId); this.#changed() })
        this.#drafts.saved(changeId)
        this.#changed()
      },
      failed: (changeId, says, { reason, message }) => {
        this.#steps.lost(changeId)
        if (!this.#drafts.refused(changeId, { reason, message, by: undefined })) this.#tell(says === '' ? message : `${says} was not saved. ${message}`)
        this.#changed()
      },
    })
    this.#view = this.#look()
    this.#line.dial()
  }

  readonly subscribe = (listener: () => void): (() => void) => { this.#listeners.add(listener); return () => { this.#listeners.delete(listener) } }
  readonly view = (): WorkView<Reader> => this.#view
  readonly edit = (edits: readonly RawEdit[], says: string, since = this.#copy.revision): Attempt | undefined => { const made = this.#make(edits, says, since); return typeof made === 'string' ? undefined : made }
  readonly begin = (drafting: Drafting): Draft => this.#drafts.begin(drafting)
  readonly typeAgain = (lost: Lost): Attempt | undefined => {
    const made = this.#change((changeId) => this.#copy.again(lost.edits, changeId, lost.says))
    if (typeof made !== 'string') return made
    this.forget(String(lost.turn))
    return undefined
  }
  readonly undo = (): Promise<void> => this.#steps.undo()
  readonly redo = (): Promise<void> => this.#steps.redo()
  readonly here = (place: string): void => {
    this.#place = place
    this.#placeAt = undefined
    this.#sayAddress()
    if (this.#placing) return
    this.#placing = true
    this.#life.after(mostSeldom, () => { this.#placing = false; this.#sayPlace() })
  }
  readonly ask: FileHost<Reader>['ask'] = (action, input, reply) => this.#wire.calls.ask(action, input, reply, this.#lastConnection)
  readonly sendFile: FileHost<Reader>['sendFile'] = async (file) => {
    this.#sending++
    this.#changed()
    try { return await this.#wire.sendFile(file) } finally { this.#sending--; this.#changed() }
  }
  readonly canDo = (edit: string): boolean => this.#parts.serverDoes?.has(edit) ?? true
  readonly openFile = (id: string, place?: string): void => { if (id.startsWith(uploaded)) this.showSource({ id, page: pageIn(place) }); else this.#parts.openFile(id, place) }
  readonly showSource = (source: CitedPage | undefined): void => { this.#source = source; this.#changed() }
  readonly goTo = (place: string): void => { this.#goTo = { place: this.#copy.reader.anchorFor(place) ?? place, turn: (this.#goTo?.turn ?? 0) + 1 }; this.#changed() }
  readonly forget = (id: string): void => {
    this.#lost = this.#lost.filter((lost) => String(lost.turn) !== id)
    this.#notices = this.#notices.filter((notice) => notice.id !== id)
    this.#changed()
  }
  readonly forgetKept = (): void => { this.#kept = []; this.#changed() }
  readonly endSignature = async (): Promise<void> => { await this.#wire.calls.act('decide', { id: this.#parts.id, decisions: [{ item: 'signature', choice: 'end' }] }, this.#lastConnection) }
  readonly finish = (): Promise<Finished> => {
    this.#drafts.finish()
    return new Promise((go) => { this.#whenFinished = [...this.#whenFinished, go]; this.#letFinish() })
  }
  readonly refresh = (): void => { if (this.#ended === undefined) this.#line.dial() }
  readonly close = (): void => {
    this.#stop()
    this.#listeners.clear()
    const go = this.#whenFinished
    this.#whenFinished = []
    for (const each of go) each({ done: false, why: 'This file was closed' })
  }
  #stop(): void {
    this.#holds.lineLost()
    this.#catchUp.stop()
    this.#work.stop()
    this.#life.close()
  }
  #letFinish(): void {
    const now = standing({ ...this.#view, says: this.#title, isRefused: this.#lost.length > 0 || this.#drafts.kept.some((kept) => kept.message !== undefined) }), go = this.#whenFinished
    if (now === undefined || go.length === 0) return
    this.#whenFinished = []
    for (const each of go) each(now)
  }

  #sayAddress(): void {
    const at = this.#place === undefined || !this.#isOpen ? undefined : this.#addressOf(this.#place)
    if (at === undefined || at === this.#placeAt) return
    this.#placeAt = at
    this.#parts.placed(at)
  }
  #addressOf(place: string): string {
    const parts = place.split('/')
    for (let of = parts.length; of > 0; of--) {
      const address = this.#copy.reader.addressOf(UserText.parse(parts.slice(0, of).join('/')))
      if (address !== undefined) return address
    }
    return place
  }
  #make(edits: readonly RawEdit[], says: string, since: number): string | Attempt {
    return this.#change((changeId) => this.#copy.edit(edits, this.#context.fresh(), changeId, says, since), (changeId) => { this.#work.add(changeId, edits, says, since, this.#copy.waiting.map((w) => w.changeId)) })
  }
  #change(make: (changeId: string) => ReturnType<LocalCopy<Reader, Writer>['again']>, otherwise?: (changeId: string) => void): string | Attempt {
    if (!this.#isOpen) return { index: 0, refusal: refuse('not_allowed', 'This file is closed') }
    if (this.#isSigned) return { index: 0, refusal: refuse('not_allowed', 'This file is digitally signed, and a change ends the signature. Choose “Edit anyway” first') }
    if (this.#may === 'viewer') return { index: 0, refusal: refuse('not_allowed', 'You can look at this file, and not change it') }
    const changeId = this.#wire.calls.freshChangeId(), made = make(changeId)
    if ('refusal' in made) {
      if (otherwise === undefined || !this.#context.lacked) return made
      this.#steps.sent(changeId)
      otherwise(changeId)
    } else {
      this.#steps.sent(changeId)
      this.#catchUp.sent(made.turn)
      this.#send(made)
    }
    this.#changed()
    return changeId
  }
  #send(waiting: LocalCopy<Reader, Writer>['waiting'][number]): void {
    this.#line.send({ kind: 'change', turn: waiting.turn, baseRevision: waiting.base, changeId: waiting.changeId, edits: waiting.recorded.edits, says: waiting.says })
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
      case 'now': if (message.revision !== undefined && message.revision > this.#copy.revision && !this.#catchUp.running) this.#line.dial(); return
      case 'watching': case 'files': return
    }
    this.#changed()
  }
  #welcome(message: Extract<FromServer, { readonly kind: 'welcome' }>): void {
    if (this.#role !== message.role && atLeast(this.#role, message.role)) { this.#parts.mayLess(this.#allKept()); return }
    this.#connection = message.connection
    this.#lastConnection = message.connection
    this.#isHidden = false
    this.#doubt = undefined
    this.#title = message.title
    this.#parts.titled(message.title)
    const isSameRole = this.#role === message.role
    this.#role = message.role
    this.#people = message.people
    this.#wire.calls.heardGeneration(message.generation)
    const behind = message.reload || !isSameRole || (message.missed === undefined && message.revision !== this.#copy.revision)
    if (behind) this.#catchUp.begin(this.#copy.waiting.map((w) => w.turn))
    else for (const change of message.missed ?? []) this.#take(change)
    if (!this.#line.isWelcome) this.#greeted(message.nowEvery)
    this.#catchUp.look()
    this.#work.look()
  }
  #greeted(nowEvery: number | undefined): void {
    this.#state = 'connected'
    this.#line.welcomed(nowEvery)
    for (const waiting of this.#copy.waiting) this.#send(waiting)
    this.#holds.lineBack()
    this.#placeSent = undefined
    this.#sayPlace()
  }
  #take(change: Change): void {
    this.#steps.saved(change.changeId, change.id)
    this.#takeIn(change)
    this.#drafts.saved(change.changeId)
    this.#work.saved(change.changeId, change.revision)
  }
  #takeIn(change: Change): void {
    if (this.#catchUp.running) { this.#catchUp.heard(change, this.#copy.waiting.find((w) => w.changeId === change.changeId)?.turn); return }
    if (change.revision > this.#copy.revision + 1) { this.#line.dial(); return }
    if (change.revision > this.#copy.revision) { this.#isSigned = false; this.#add(this.#copy.take(change)); if (change.session !== this.#lastConnection) this.#parts.othersChanged() }
    else if (this.#copy.waiting.some((w) => w.changeId === change.changeId)) this.#drop(change.changeId)
  }
  #drop(changeId: string): void {
    const mine = this.#copy.waiting.find((w) => w.changeId === changeId)
    if (mine !== undefined) this.#add(this.#copy.refused(mine.turn, { refused: 'deleted', message: '' }).slice(1))
  }
  #refused(message: Extract<FromServer, { readonly kind: 'refused' }>): void {
    const person = this.#people.find((p) => p.id === message.by || p.connection === message.by || p.name === message.by)
    if (this.#holds.refused(message.turn, { reason: message.refused, message: message.message, by: person })) return
    this.#add(this.#copy.refused(message.turn, { refused: message.refused, message: message.message }), person)
    this.#catchUp.answered(message.turn)
    if (message.refused === 'not_allowed') this.#parts.stopped()
  }
  #reload(snapshot: Snapshot, saved: ReadonlySet<string>, later: readonly Change[]): void {
    this.#isSigned = snapshot.signed
    this.#add(this.#copy.reload(snapshot.bytes, snapshot.revision, saved))
    for (const change of later) this.#take(change)
    this.#changed()
  }
  get #isOpen(): boolean { return this.#ended === undefined && !this.#isHidden }
  get #may(): Role { return this.#isSigned || this.#parts.onlyReads() ? 'viewer' : this.#role }
  #closed(why: Extract<FromServer, { readonly kind: 'closed' }>['why']): void {
    if (why === 'maintenance' || why === 'moved') { this.#holds.lineLost(); this.#line.closedBy(why) } else if (why === 'restored') this.#line.dial()
    else if (why === 'deleted') this.#end(why)
    else {
      const doubt = this.#doubt = {}, still = (then: () => void): void => { if (this.#doubt === doubt) { then(); this.#changed() } }
      this.#life.after(longestDoubt, () => { still(() => { this.#hide() }) })
      this.#wire.ticket().then(() => { still(() => { this.#hide(); this.#end(why) }) }).catch((error: unknown) => { report(error, (failure) => { still(() => { this.#failed(failure) }) }) })
    }
  }
  #hide(): void {
    if (!this.#isOpen) return
    this.#drafts.finish()
    this.#kept = [...this.#kept, ...this.#drafts.giveBack()]
    this.#isHidden = true
    this.#parts.endedFor()
  }
  #end(why: Exclude<Ended, 'checking'>): void {
    if (this.#ended !== undefined) return
    this.#kept = this.#allKept()
    this.#ended = why
    this.#stop()
    if (why !== 'unreadable' && !this.#isHidden) this.#parts.endedFor()
  }
  #failed(failure: Failure): void {
    if (isPassing(failure)) { this.#moved('offline'); this.#line.dial(); return }
    if (failure.reason === 'signed_out') { this.#moved('offline'); return }
    this.#end(failure.reason === 'deleted' ? 'deleted' : ['not_allowed', 'not_found'].includes(failure.reason) ? 'no_access' : 'unreadable')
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
  #add(lost: readonly Lost[], by?: PersonHere): void {
    for (const one of lost) {
      this.#steps.lost(one.changeId)
      this.#work.lost(one.changeId)
      if (!this.#drafts.refused(one.changeId, { reason: one.reason, message: one.message, by })) this.#lost = [...this.#lost, one]
    }
  }
  #allKept(): readonly Kept[] {
    const unsaved = [...this.#copy.waiting, ...this.#work.waiting].filter(({ changeId, says }) => says !== '' && !this.#drafts.owns(changeId)).map(({ says }) => ({ place: '', text: says, message: 'This was not saved' }))
    return [...this.#kept, ...this.#drafts.kept, ...this.#lost.map(({ says, message }) => ({ place: '', text: says, message })), ...unsaved]
  }
  #tell(message: string): void { this.#notices = [...this.#notices, { id: `notice-${++this.#noticed}`, message }]; this.#changed() }
  #changed(): void {
    this.#view = this.#look()
    this.#sayAddress()
    for (const listener of this.#listeners) listener()
    this.#letFinish()
  }
  #look(): WorkView<Reader> {
    const { reader } = this.#copy, connected = this.#state === 'connected', isOpen = this.#isOpen, isLive = this.#ended === undefined, may = this.#may !== 'viewer' && isOpen && connected
    return {
      id: this.#parts.id, kind: this.#parts.kind, reader, version: this.#copy.version, revision: this.#copy.revision, title: this.#title, role: this.#may, hasRole: this.#role, signed: this.#isSigned, uploaded: this.#parts.snapshot.uploaded,
      me: this.#people.find((p) => p.connection === this.#connection) ?? this.#parts.me, people: isOpen ? this.#people.filter((p) => p.connection !== this.#connection) : [], held: this.#holds.others,
      waiting: isLive ? this.#copy.waiting.length + this.#work.waiting.length + this.#steps.running + this.#sending : 0, unfinished: isLive ? this.#drafts.unfinished + this.#lost.length : 0,
      connected, line: connected && this.#catchUp.running ? 'connecting' : this.#state, ended: this.#ended ?? (isOpen ? undefined : 'checking'), kept: isLive && !isOpen ? this.#allKept() : this.#kept, canUndo: may && this.#steps.canUndo, canRedo: may && this.#steps.canRedo,
      lost: [], toAsk: isOpen ? this.#lost : [], source: isOpen ? this.#source : undefined, notices: this.#notices, goTo: this.#goTo,
      comments: isOpen ? reader.margin.comments : [], sources: isOpen ? reader.margin.sources : [], addressOf: (anchor) => isOpen ? reader.addressOf(UserText.parse(anchor)) : undefined,
    }
  }
}
