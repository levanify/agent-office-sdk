import type { ReactNode } from 'react'
import { fileKinds, type FileKind, type PersonHere } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { HasMargin } from '@office/draw'
import { Calls, type InputOf } from './calls.ts'
import type { Door } from './door.ts'
import { Failure, failureFrom, report } from './failure.ts'
import type { WorkHost } from './file-connection.ts'
import { Library, outcomeOf, type Outcome } from './library.ts'
import type { Office } from './office.ts'
import { Papers } from './papers.ts'
import { PersonPages, type Access, type ApprovalShown, type Invite, type Key, type Me, type People } from './person-pages.ts'
import { Resource, Shelf } from './resource.ts'
import { Session } from './session.ts'
import { Store } from './store.ts'
import { Wire, type Snapshot } from './wire.ts'

export interface OpenParts { readonly wire: Wire; readonly id: string; readonly kind: FileKind; readonly snapshot: Snapshot; readonly me: PersonHere; readonly openFile: (id: string, place?: string) => void; readonly othersChanged: () => void; readonly placed: (place: string) => void; readonly titled: (title: string) => void }
export interface Opened { readonly host: WorkHost<HasMargin>; readonly editor: () => ReactNode }
export type OpenerOf = (parts: OpenParts) => Opened
export type Openers = Readonly<Record<FileKind, () => Promise<OpenerOf>>>
export type FileState =
  | { readonly state: 'opening' }
  | { readonly state: 'open'; readonly opened: Opened }
  | { readonly state: 'failed'; readonly failure: Failure }

export interface ToApprove { readonly ids: string; readonly after: () => void }
export interface Saying { readonly id: number; readonly message: string }

const keyOf = ({ person, organisation }: Me): string => `${person.id} ${organisation.id}`
const shortly = 7_000
const everySoOften = 20_000
const beforeGoing = 1_500
const toFinishSaving = 15_000

export class Connection {
  readonly calls: Calls
  readonly wire: Wire
  readonly pages: PersonPages
  readonly session: Session
  readonly library: Library
  readonly papers: Papers
  readonly people: Resource<People>
  readonly keys: Resource<readonly Key[]>
  readonly invites: Resource<readonly Invite[]>
  readonly access: Shelf<Access>
  readonly approvals: Shelf<readonly ApprovalShown[]>
  readonly toApprove = new Store<readonly ToApprove[]>([])
  readonly sayings = new Store<readonly Saying[]>([])
  readonly #office: Office
  readonly #openers: Openers
  readonly #life = new Lifetime()
  readonly #files = new Map<string, Store<FileState>>()
  #said = 0
  #whose: string | undefined
  #renewing = false
  #watching: Lifetime | undefined
  #going: (() => void) | undefined

  constructor(office: Office, door: Door, openersFor: (wire: Wire) => Openers) {
    this.#office = office
    this.calls = new Calls(door, this.#life, () => { this.#signedOut() })
    this.pages = new PersonPages(this.calls)
    this.wire = new Wire(door, this.calls, this.pages.ticket)
    this.#openers = openersFor(this.wire)
    this.session = new Session(this.pages, this.calls, (me) => { this.#came(me) })
    this.library = new Library(this.wire)
    this.papers = new Papers(this.wire)
    this.people = new Resource(this.pages.people)
    this.keys = new Resource(this.pages.keys)
    this.invites = new Resource(this.pages.invites)
    this.access = new Shelf(this.pages.access)
    this.approvals = new Shelf<readonly ApprovalShown[]>((ids) => Promise.all(ids.split(' ').map(this.pages.approval)))
  }

  readonly say = (message: string): void => {
    const id = ++this.#said
    this.sayings.put([...this.sayings.view(), { id, message }])
    this.#life.after(shortly, () => { this.sayings.put(this.sayings.view().filter((saying) => saying.id !== id)) })
  }
  readonly follow = (outcomes: Outcome | readonly Outcome[], after: () => void): void => {
    const ids = [outcomes].flat().flatMap(({ approval }) => approval === undefined ? [] : [approval]).join(' ')
    if (ids === '') after(); else this.toApprove.put([...this.toApprove.view(), { ids, after }])
  }
  readonly answered = (ids: string): void => { this.toApprove.put(this.toApprove.view().filter((asked) => asked.ids !== ids)) }
  readonly share = async (id: string, change: InputOf<'share'>['change']): Promise<void> => {
    const reply = await this.calls.act('share', { id, change }), again = this.access.of(id).refresh
    this.follow(outcomeOf(reply.approvalUrl), () => { void again() })
    await again()
  }
  readonly decide = async (ids: readonly string[], yes: boolean): Promise<void> => {
    try { for (const id of ids) await this.papers.decide(id, id, yes ? 'approve' : 'decline') }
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
  readonly again = (id: string): void => { const file = this.#files.get(id); if (file !== undefined) { this.#let(file); file.put({ state: 'opening' }); void this.#open(id, file) } }
  readonly prepare = (kind: FileKind): void => { this.#openers[kind]().catch((error: unknown) => { report(error, () => undefined) }) }
  readonly leave = (id: string): void => {
    const file = this.#files.get(id)
    this.#files.delete(id)
    if (file !== undefined) this.#let(file)
  }
  readonly revisionOf = (id: string): number | undefined => {
    const now = this.#files.get(id)?.view()
    return now?.state === 'open' ? now.opened.host.view().revision : undefined
  }
  readonly unsaved = (): number => [...this.#files.values()].reduce((sum, file) => { const now = file.view(); return sum + (now.state === 'open' ? now.opened.host.view().waiting : 0) }, 0)
  readonly signedInAgain = (): void => { void this.session.again() }

  readonly wake = (): void => {
    this.#going?.()
    this.#going = undefined
    if (this.#watching !== undefined) return
    const watching = new Lifetime()
    this.#watching = watching
    watching.every(everySoOften, () => { if (document.visibilityState === 'visible') this.#freshen() })
    watching.listen<WindowEventMap, 'focus'>(window, 'focus', () => { this.#freshen() })
    watching.listen<WindowEventMap, 'beforeunload'>(window, 'beforeunload', (event) => { if (this.unsaved() > 0) event.preventDefault() })
    void this.session.who()
    this.#openAll()
  }
  readonly rest = (): void => {
    this.#going ??= this.#life.after(beforeGoing, () => {
      this.#going = undefined
      this.#watching?.close()
      this.#watching = undefined
      for (const file of this.#files.values()) this.#let(file)
      this.#files.clear()
    })
  }

  #freshen(): void { if (this.session.me !== undefined) this.library.refresh().catch((error: unknown) => { report(error, () => undefined) }) }
  #openAll(): void { for (const id of this.#office.view().tabs) if (this.file(id).view().state !== 'open') void this.#open(id, this.file(id)) }
  async #open(id: string, file: Store<FileState>): Promise<void> {
    const current = (): boolean => this.#files.get(id) === file && file.view().state !== 'open'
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
      const open = await this.#openers[kind]()
      if (!current()) return
      const { person } = me, opened = open({ wire: this.wire, id, kind, snapshot: { ...snapshot, title: about.title ?? snapshot.title }, me: { id: person.id, name: person.name, colour: person.colour, connection: '' }, openFile: this.#office.open, othersChanged: () => { this.#office.mark(id) }, placed: (place) => { this.#office.placed(id, place) }, titled: (title) => { this.library.learn({ id, kind, title }) } })
      file.put({ state: 'open', opened })
      this.#toPlace(id, opened)
    } catch (error) {
      report(error, (failure) => { if (current()) file.put({ state: 'failed', failure: failureFrom(failure) }) })
    }
  }
  #toPlace(id: string, opened: Opened): void { const place = this.#office.takePlace(id); if (place !== undefined) opened.host.goTo(place) }
  #let(file: Store<FileState>): void {
    const now = file.view()
    if (now.state !== 'open') return
    const { host } = now.opened, close = this.#life.after(toFinishSaving, host.close)
    void host.settled().then(() => { close(); host.close() })
  }
  readonly signOut = async (): Promise<void> => {
    const unsaved = this.unsaved()
    if (unsaved > 0) throw new Failure('unsaved', `${unsaved === 1 ? 'One change is' : `${unsaved} changes are`} not saved yet. Wait a moment, and sign out then`)
    this.#startAfresh()
    await this.session.signOut()
  }
  #came(me: Me): void {
    if (this.#whose !== undefined && this.#whose !== keyOf(me)) this.#startAfresh()
    this.#whose = keyOf(me)
    for (const file of this.#files.values()) { const now = file.view(); if (now.state === 'open') now.opened.host.refresh() }
    this.#openAll()
  }
  #startAfresh(): void {
    for (const id of this.#office.view().tabs) this.#office.close(id)
    for (const shelf of [this.access, this.approvals, this.papers.history, this.papers.draft, this.papers.comparison]) shelf.clear()
    this.library.clear()
    this.#whose = undefined
  }
  #signedOut(): void {
    this.session.ended()
    this.renew()
  }
  readonly renew = (): void => {
    const { signIn } = this.#office.settings
    if (signIn === undefined || this.#renewing) return
    this.#renewing = true
    signIn().then(this.#office.signIn).catch((error: unknown) => { report(error, () => { this.session.ended() }) }).finally(() => { this.#renewing = false })
  }
}
