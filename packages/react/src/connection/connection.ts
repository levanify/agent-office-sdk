import type { ReactNode } from 'react'
import { fileKinds, type FileKind, type PersonHere } from '@office/core'
import { screenAt } from './addresses.ts'
import { Lifetime, type Kept } from '@office/draw/editor'
import type { HasMargin } from '@office/draw'
import { Calls, type InputOf } from './calls.ts'
import type { Door } from './door.ts'
import { Failure, failureFrom, report } from './failure.ts'
import type { WorkHost } from './file-connection.ts'
import { Library, outcomeOf, type Outcome } from './library.ts'
import type { Office } from './office.ts'
import { LibraryLine } from './library-line.ts'
import { Papers } from './papers.ts'
import { PersonPages, type Access, type ApprovalShown, type Invite, type Key, type Me, type Ownerless, type People, type PlanAndUse, type SigningKey, type Ways } from './person-pages.ts'
import { Scope, type Resource, type Shelf } from './resource.ts'
import { Session } from './session.ts'
import { isSaved, standing, type Finished } from './standing.ts'
import { Store } from './store.ts'
import { Wire, type Snapshot, type SourceFile } from './wire.ts'

export interface OpenParts { readonly wire: Wire; readonly id: string; readonly kind: FileKind; readonly snapshot: Snapshot; readonly me: PersonHere; readonly serverDoes: ReadonlySet<string> | undefined; readonly toReview: (address: string) => void; readonly toApprove: (address: string | undefined, left: () => void) => void; readonly openFile: (id: string, place?: string) => void; readonly othersChanged: () => void; readonly placed: (place: string) => void; readonly titled: (title: string) => void; readonly mayLess: (kept: readonly Kept[]) => void; readonly endedFor: () => void; readonly onlyReads: () => boolean; readonly stopped: () => void; readonly kept: readonly Kept[] }
export interface Opened { readonly host: WorkHost<HasMargin>; readonly editor: () => ReactNode }
export type OpenerOf = (parts: OpenParts) => Promise<Opened>
export type Openers = Readonly<Record<FileKind, () => Promise<OpenerOf>>>
export type FileState =
  | { readonly state: 'opening' }
  | { readonly state: 'open'; readonly opened: Opened }
  | { readonly state: 'failed'; readonly failure: Failure }

export interface ToApprove { readonly ids: string; readonly after: () => void; readonly left: () => void }
export type TakenBack = 'done' | 'needs_review' | 'left'
export interface Leaving { readonly id: string; readonly title: string; readonly why: string }
export interface Saying { readonly id: number; readonly message: string }

const keyOf = ({ person, organisation }: Me): string => `${person.id} ${organisation.id}`
const shortly = 7_000
const everySoOften = 20_000
const lookAgainAfter = 120_000
const whileAgentDecides = 3_000
const beforeGoing = 1_500

export class Connection {
  readonly calls: Calls
  readonly wire: Wire
  readonly pages: PersonPages
  readonly session: Session
  readonly library: Library
  readonly papers: Papers
  readonly people: Resource<People>
  readonly planAndUse: Resource<PlanAndUse>
  readonly keys: Resource<readonly Key[]>
  readonly invites: Resource<readonly Invite[]>
  readonly signingKeys: Resource<readonly SigningKey[]>
  readonly ownerless: Resource<readonly Ownerless[]>
  readonly ways: Resource<Ways>
  readonly sources: Shelf<SourceFile>
  readonly access: Shelf<Access>
  readonly approvals: Shelf<readonly ApprovalShown[]>
  readonly toApprove: Store<readonly ToApprove[]>
  readonly sayings: Store<readonly Saying[]>
  readonly leaving: Store<readonly Leaving[]>
  readonly kept: Store<ReadonlyMap<string, readonly Kept[]>>
  readonly #scope = new Scope()
  readonly #office: Office
  readonly #openers: Openers
  readonly #life = new Lifetime()
  readonly #line: LibraryLine
  readonly #attempts = new Map<Store<FileState>, object>()
  readonly #files = new Map<string, Store<FileState>>()
  readonly #finishing = new Map<string, object>()
  #said = 0
  #whose: string | undefined
  #renewing: 'no' | 'now' | 'just' = 'no'
  readonly #serverDoes = new Map<FileKind, Promise<ReadonlySet<string> | undefined>>()
  #watching: Lifetime | undefined
  #going: (() => void) | undefined
  #guard: Lifetime | undefined

  constructor(office: Office, door: Door, openersFor: (wire: Wire) => Openers) {
    this.#office = office
    this.calls = new Calls(door, this.#life, (why) => { this.#signedOut(why) })
    this.pages = new PersonPages(this.calls)
    this.wire = new Wire(door, this.calls, this.pages.ticket)
    this.#openers = openersFor(this.wire)
    this.session = new Session(this.pages, this.calls, { came: (me) => { this.#came(me) }, isRenewing: () => this.#renewing === 'now' })
    this.toApprove = this.#scope.store<readonly ToApprove[]>([])
    this.sayings = this.#scope.store<readonly Saying[]>([])
    this.leaving = this.#scope.store<readonly Leaving[]>([])
    this.kept = this.#scope.store<ReadonlyMap<string, readonly Kept[]>>(new Map())
    this.library = new Library(this.wire, this.#scope)
    this.papers = new Papers(this.wire, this.#scope)
    this.#line = new LibraryLine(door, this.pages.ticket, (workspaces) => { this.#freshen(workspaces) })
    this.people = this.#scope.resource(this.pages.people)
    this.planAndUse = this.#scope.resource(this.pages.planAndUse)
    this.keys = this.#scope.resource(this.pages.keys)
    this.invites = this.#scope.resource(this.pages.invites)
    this.signingKeys = this.#scope.resource(this.pages.signingKeys)
    this.ownerless = this.#scope.resource(this.pages.ownerless)
    this.ways = this.#scope.resource(this.pages.ways)
    this.sources = this.#scope.shelf(this.wire.source)
    this.access = this.#scope.shelf(this.pages.access)
    this.approvals = this.#scope.shelf<readonly ApprovalShown[]>((ids) => Promise.all(ids.split(' ').map(this.pages.approval)))
  }

  readonly say = (message: string): void => {
    const id = ++this.#said
    this.sayings.put([...this.sayings.view(), { id, message }])
    this.#life.after(shortly, () => { this.sayings.put(this.sayings.view().filter((saying) => saying.id !== id)) })
  }
  readonly follow = (outcomes: Outcome | readonly Outcome[], after: () => void, left: () => void = () => undefined): void => {
    const ids = [outcomes].flat().flatMap(({ approval }) => approval === undefined ? [] : [approval]).join(' ')
    if (ids === '') after(); else this.toApprove.put([...this.toApprove.view(), { ids, after, left }])
  }
  readonly takeBack = async (of: readonly string[], what: string): Promise<TakenBack> => {
    const caller = this.calls.caller(), done = await this.papers.undo(of)
    caller.check()
    if (done.review !== undefined) { this.toReview(done.review); return 'needs_review' }
    if (done.approval !== undefined) {
      try {
        const approved = await caller.wait(() => new Promise<boolean>((go) => { this.follow(done, () => { go(true) }, () => { go(false) }) }))
        caller.check()
        if (!approved) return 'left'
      } catch (error) {
        if (error instanceof Failure && (error.reason === 'someone_else' || error.reason === 'closed')) return 'left'
        throw error
      }
    }
    this.say(`Took back: ${what}`)
    return 'done'
  }
  readonly toReview = (address: string): void => { this.#office.show(screenAt(address).screen); this.say('Others have changed some of it since. Decide what goes back') }
  readonly answered = (ids: string): void => { this.toApprove.put(this.toApprove.view().filter((asked) => asked.ids !== ids)) }
  readonly share = async (id: string, change: InputOf<'share'>['change']): Promise<void> => {
    const reply = await this.calls.act('share', { id, change }), again = this.access.of(id).refresh
    this.follow(outcomeOf(reply.approvalUrl), () => { void again() })
    await again()
  }
  readonly decide = async (ids: readonly string[], yes: boolean): Promise<void> => {
    try { for (const id of ids) await this.papers.decide(id, [{ item: id, choice: yes ? 'approve' : 'decline' }]) }
    finally { await Promise.all([this.library.refresh(), this.access.refresh(), this.approvals.refresh()]) }
  }
  readonly file = (id: string): Store<FileState> => {
    const there = this.#files.get(id)
    if (there !== undefined) return there
    const made = new Store<FileState>({ state: 'opening' })
    this.#files.set(id, made)
    return made
  }
  readonly arrive = (id: string): void => {
    const file = this.file(id), now = file.view()
    if (now.state === 'open') this.#toPlace(id, now.opened)
    else if (this.#watching !== undefined) void this.#open(id, file)
  }
  readonly offered = (id: string): void => {
    if (this.library.entry(id) === undefined) this.calls.act('fetch', { id, what: 'outline', limit: 1 }).then(({ type, title = '' }) => { const kind = fileKinds.find((k) => k === type); if (kind !== undefined) this.library.learn({ id, kind, title }) }).catch((error: unknown) => { report(error, () => undefined) })
  }
  readonly again = (id: string): void => {
    const file = this.#files.get(id)
    if (file === undefined) return
    this.#attempts.delete(file)
    this.#hostOf(id)?.close()
    this.papers.forget(id)
    file.put({ state: 'opening' })
    void this.#open(id, file)
  }
  readonly prepare = (kind: FileKind): void => { this.#openers[kind]().catch((error: unknown) => { report(error, () => undefined) }) }
  readonly handOver = (id: string): void => { void this.#hostOf(id)?.finish() }
  readonly finished = async (id: string): Promise<void> => {
    const end = await this.#hostOf(id)?.finish() ?? this.#standing(id)
    if (!end.done) throw new Failure('unsaved', end.why)
  }
  readonly leave = (id: string): void => {
    const host = this.#hostOf(id), ask = (why: string): void => { this.leaving.put([...this.leaving.view().filter((one) => one.id !== id), { id, title: this.#titleOf(id), why }]) }, left = this.#standing(id)
    if (this.#finishing.has(id)) { ask('Your last changes are still being saved'); return }
    if (!left.done) { ask(left.why); return }
    const finished = host?.finish()
    if (host === undefined || finished === undefined || isSaved(host.view())) { this.leaveAnyway(id); return }
    const leaving = {}
    this.#finishing.set(id, leaving)
    void finished.then((end) => {
      if (this.#finishing.get(id) !== leaving) return
      this.#finishing.delete(id)
      if (this.#hostOf(id) !== host) return
      if (end.done) this.leaveAnyway(id); else ask(end.why)
    })
  }
  readonly stay = (id: string): void => {
    this.#finishing.delete(id)
    this.leaving.put(this.leaving.view().filter((one) => one.id !== id))
  }
  readonly leaveAnyway = (id: string): void => {
    this.stay(id)
    this.#hostOf(id)?.close()
    this.#files.delete(id)
    this.forgetKept(id)
    this.#office.drop(id)
  }
  readonly revisionOf = (id: string): number | undefined => this.#hostOf(id)?.view().revision
  readonly isUnsaved = (id: string): boolean => { const host = this.#hostOf(id); return this.kept.view().has(id) || host !== undefined && !isSaved(host.view()) }
  readonly forgetKept = (id: string): void => { if (this.kept.view().has(id)) this.kept.put(new Map([...this.kept.view()].filter(([of]) => of !== id))) }
  readonly signedInAgain = (): void => { void this.session.again() }

  readonly wake = (): void => {
    this.#going?.()
    this.#going = undefined
    if (this.#watching !== undefined) return
    const watching = new Lifetime()
    this.#watching = watching
    watching.every(everySoOften, () => { if (document.visibilityState === 'visible' && !this.#line.connected) this.#freshen([]) })
    watching.every(lookAgainAfter, () => { if (document.visibilityState === 'visible') void this.session.look() })
    watching.every(whileAgentDecides, () => { if (document.visibilityState === 'visible') void this.papers.followAgent() })
    watching.listen<DocumentEventMap, 'visibilitychange'>(document, 'visibilitychange', () => { this.#watchLibrary() })
    watching.until(this.#line.rest)
    watching.listen<WindowEventMap, 'focus'>(window, 'focus', () => { if (this.#office.settings.signIn === undefined && this.session.view().state === 'out') this.signedInAgain(); else { void this.session.look(); if (!this.#line.connected) this.#freshen([]) } })
    this.#guardWork()
    this.#watchLibrary()
    void this.session.who()
    this.#openAll()
  }
  readonly rest = (): void => {
    this.#going ??= this.#life.after(beforeGoing, () => {
      this.#going = undefined
      this.#watching?.close()
      this.#watching = undefined
      for (const [id, file] of this.#files) this.#rested(id, file)
    })
  }
  #guardWork(): void {
    if (this.#guard !== undefined) return
    this.#guard = new Lifetime()
    this.#guard.listen<WindowEventMap, 'beforeunload'>(window, 'beforeunload', (event) => { if ([...this.#files.keys()].some(this.isUnsaved)) event.preventDefault() })
  }
  #rested(id: string, file: Store<FileState>): void {
    const host = this.#hostOf(id)
    void host?.finish()
    const life = new Lifetime(), look = (): void => {
      if (this.#watching !== undefined || this.#files.get(id) !== file) { life.close(); return }
      if (host !== undefined && !isSaved(host.view())) return
      life.close()
      host?.close()
      this.#files.delete(id)
      if (this.#files.size === 0) { this.#guard?.close(); this.#guard = undefined }
    }
    if (host !== undefined) life.follow(host.subscribe, look)
    look()
  }
  #keep(id: string, words: readonly Kept[]): void { if (words.length > 0) this.kept.put(new Map([...this.kept.view(), [id, words]])) }
  #titleOf(id: string): string { return this.#hostOf(id)?.view().title ?? this.library.entry(id)?.title ?? '' }
  #standing(id: string): Finished { return standing({ waiting: 0, unfinished: 0, connected: false, isRefused: false, kept: this.kept.view().get(id) ?? [], says: this.#titleOf(id) }) ?? { done: true } }
  #hostOf(id: string): WorkHost<HasMargin> | undefined { const now = this.#files.get(id)?.view(); return now?.state === 'open' ? now.opened.host : undefined }

  #watchLibrary(): void { if (document.visibilityState === 'hidden') this.#line.rest(); else if (this.#watching !== undefined && this.session.me !== undefined) this.#line.watch() }
  #freshen(workspaces: readonly string[]): void {
    if (this.session.me === undefined) return
    this.library.changedIn(workspaces).catch((error: unknown) => { report(error, () => undefined) })
    for (const shelf of [this.access, this.approvals, this.papers.draft]) void shelf.refresh()
  }
  #openAll(): void { for (const id of this.#office.view().tabs) if (this.file(id).view().state !== 'open') void this.#open(id, this.file(id)) }
  async #open(id: string, file: Store<FileState>): Promise<void> {
    const attempt = {}, current = (): boolean => this.#attempts.get(file) === attempt && this.#files.get(id) === file && file.view().state !== 'open'
    if (this.#attempts.has(file)) return
    this.#attempts.set(file, attempt)
    try {
      const me = await this.session.who()
      if (me === undefined || !current()) return
      this.#whose ??= keyOf(me)
      const guess = fileKinds.find((kind) => kind === this.library.entry(id)?.kind)
      if (guess !== undefined) this.prepare(guess)
      const [about, snapshot] = await Promise.all([this.calls.act('fetch', { id, what: 'outline', limit: 1 }), this.wire.snapshot(id)])
      const kind = fileKinds.find((k) => k === about.type)
      if (kind === undefined) throw new Failure('unsupported', 'This version of the page cannot show this kind of file. Reload the page')
      this.library.learn({ id, kind, title: about.title ?? snapshot.title })
      const [open, serverDoes] = await Promise.all([this.#openers[kind](), this.#editsOf(kind, id)])
      if (!current()) return
      const { person } = me, opened = await open({ wire: this.wire, serverDoes, toReview: this.toReview, toApprove: (address, left) => { this.follow(outcomeOf(address), () => undefined, left) }, id, kind, snapshot: { ...snapshot, title: about.title ?? snapshot.title }, me: { id: person.id, name: person.name, colour: person.colour, connection: '' }, openFile: this.#office.open, othersChanged: () => { this.#office.mark(id) }, kept: this.kept.view().get(id) ?? [], mayLess: (words) => { this.#keep(id, words); this.again(id) }, onlyReads: () => this.session.me?.onlyReads === true, stopped: () => { void this.session.look() }, endedFor: () => { this.#forget(id) }, placed: (place) => { this.#office.placed(id, place) }, titled: (title) => { this.library.learn({ id, kind, title }) } })
      if (!current()) { opened.host.close(); return }
      file.put({ state: 'open', opened })
      this.forgetKept(id)
      this.#toPlace(id, opened)
    } catch (error) {
      report(error, (failure) => { if (current()) file.put({ state: 'failed', failure: failureFrom(failure) }) })
    } finally { if (this.#attempts.get(file) === attempt) this.#attempts.delete(file) }
  }
  #editsOf(kind: FileKind, id: string): Promise<ReadonlySet<string> | undefined> {
    const known = this.#serverDoes.get(kind) ?? this.wire.edits(id).catch((error: unknown) => report(error, () => { this.#serverDoes.delete(kind); return undefined }))
    this.#serverDoes.set(kind, known)
    return known
  }
  #toPlace(id: string, opened: Opened): void { const place = this.#office.takePlace(id); if (place !== undefined) opened.host.goTo(place) }
  #forget(id: string): void {
    this.#office.unplaced(id)
    this.papers.forget(id)
    this.access.clear((key) => key === id)
    this.approvals.clear()
    this.sources.clear()
  }
  readonly signOut = async (): Promise<void> => {
    await Promise.all([...this.#files.keys()].map(this.finished))
    await this.session.signOut()
    this.#startAfresh()
  }
  #came(me: Me): void {
    this.#renewing = 'no'
    if (this.#whose !== undefined && this.#whose !== keyOf(me)) this.#startAfresh()
    this.#whose = keyOf(me)
    for (const file of this.#files.values()) { const now = file.view(); if (now.state === 'open') now.opened.host.refresh() }
    this.#openAll()
    this.#watchLibrary()
  }
  #startAfresh(): void {
    this.calls.forgetPerson()
    for (const id of this.#files.keys()) this.#hostOf(id)?.close()
    this.#files.clear()
    this.#serverDoes.clear()
    this.#scope.clear()
    this.#office.clear()
    this.#line.rest()
    this.#whose = undefined
  }
  #signedOut(why: string | undefined): void {
    if (this.#office.settings.signIn === undefined || this.#renewing === 'just' || why !== undefined) { this.#renewing = 'no'; this.session.ended(why) } else this.renew()
  }
  readonly renew = (): void => {
    const { signIn } = this.#office.settings
    if (signIn === undefined || this.#renewing === 'now') return
    this.#renewing = 'now'
    signIn().then((token) => { this.#renewing = 'just'; this.#office.signIn(token) }).catch((error: unknown) => { report(error, () => { this.#renewing = 'no'; this.session.ended() }) })
  }
}
