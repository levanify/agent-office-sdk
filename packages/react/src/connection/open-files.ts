import type { ReactNode } from 'react'
import { fileKinds, type ArtifactKind, type FileKind, type PersonHere } from '@office/core'
import { Lifetime, type Kept } from '@office/draw/editor'
import type { HasMargin } from '@office/draw'
import { Failure, failureFrom, report } from './failure.ts'
import type { WorkHost } from './file-connection.ts'
import type { Connection } from './connection.ts'
import { outcomeOf, type Extension } from './library.ts'
import type { Office } from './office.ts'
import type { Me } from './person-pages.ts'
import type { Wire, Snapshot } from './wire.ts'
import { isSaved, standing, type Finished } from './standing.ts'
import type { Recovery } from './edit-journal.ts'
import { privateRecovery } from './recovery-policy.ts'
import { Store } from './store.ts'

export interface OpenParts<E extends Extension = Extension> {
  readonly wire: Wire
  readonly id: string
  readonly kind: FileKind | E
  readonly recovery?: Recovery | undefined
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
export interface Opened<E extends Extension = Extension> {
  readonly host: WorkHost<HasMargin, FileKind | E>
  readonly editor: () => ReactNode
}
export type OpenerOf<E extends Extension = never> = (parts: OpenParts<E>) => Promise<Opened<E>>
export type Openers<E extends Extension = never> = Readonly<Record<FileKind | E, () => Promise<OpenerOf<E>>>>
export type FileState<E extends Extension = Extension> =
  | { readonly state: 'opening' }
  | { readonly state: 'open'; readonly opened: Opened<E> }
  | { readonly state: 'failed'; readonly failure: Failure }

type Workspace<E extends Extension> = Pick<
  Connection<E>,
  | 'library'
  | 'papers'
  | 'pages'
  | 'calls'
  | 'session'
  | 'wire'
  | 'access'
  | 'approvals'
  | 'sources'
  | 'toReview'
  | 'follow'
  | 'kept'
  | 'leaving'
>
interface Activity {
  readonly watching: () => boolean
  readonly openedBy: (me: Me) => void
}

export class OpenFiles<E extends Extension> {
  readonly #kinds: readonly (FileKind | E)[]
  readonly #workspace: Workspace<E>
  readonly #activity: Activity
  readonly #office: Office
  readonly #openers: Openers<E>
  readonly #attempts = new Map<Store<FileState<E>>, object>()
  readonly #files = new Map<string, Store<FileState<E>>>()
  readonly #finishing = new Map<string, object>()
  readonly #serverDoes = new Map<ArtifactKind, Promise<ReadonlySet<string> | undefined>>()
  #guard: Lifetime | undefined

  constructor(
    office: Office,
    openers: Openers<E>,
    workspace: Workspace<E>,
    activity: Activity,
    additional: readonly E[],
  ) {
    this.#kinds = [...fileKinds, ...additional]
    this.#office = office
    this.#openers = openers
    this.#workspace = workspace
    this.#activity = activity
  }
  readonly file = (id: string): Store<FileState<E>> => {
    const there = this.#files.get(id)
    if (there !== undefined) return there
    const made = new Store<FileState<E>>({ state: 'opening' })
    this.#files.set(id, made)
    return made
  }
  readonly arrive = (id: string): void => {
    const file = this.file(id),
      now = file.view()
    if (now.state === 'open') this.#toPlace(id, now.opened)
    else if (this.#activity.watching()) void this.#open(id, file)
  }
  readonly offered = (id: string): void => {
    if (this.#workspace.library.entry(id) === undefined)
      this.#workspace.calls
        .act('fetch', { id, what: 'outline', limit: 1 })
        .then(({ type, title = '' }) => {
          const kind = this.#kinds.find((k) => k === type)
          if (kind !== undefined) this.#workspace.library.learn({ id, kind, title })
        })
        .catch((error: unknown) => {
          report(error, () => undefined)
        })
  }
  readonly again = (id: string): void => {
    const file = this.#files.get(id)
    if (file === undefined) return
    this.#attempts.delete(file)
    this.#hostOf(id)?.close()
    this.#workspace.papers.forget(id)
    file.put({ state: 'opening' })
    void this.#open(id, file)
  }
  readonly prepare = (requested: ArtifactKind): void => {
    const kind = this.#kinds.find((item) => item === requested)
    if (kind === undefined) return
    this.#openers[kind]().catch((error: unknown) => {
      report(error, () => undefined)
    })
  }
  readonly handOver = (id: string): void => {
    void this.#hostOf(id)?.finish()
  }
  readonly finished = async (id: string): Promise<void> => {
    const end = (await this.#hostOf(id)?.finish()) ?? this.#standing(id)
    if (!end.done) throw new Failure({ reason: 'unsaved', message: end.why })
  }
  readonly leave = (id: string): void => {
    const host = this.#hostOf(id),
      ask = (why: string): void => {
        this.#workspace.leaving.put([
          ...this.#workspace.leaving.view().filter((one) => one.id !== id),
          { id, title: this.#titleOf(id), why },
        ])
      },
      left = this.#standing(id)
    if (this.#finishing.has(id)) {
      ask('Your last changes are still being saved')
      return
    }
    if (!left.done) {
      ask(left.why)
      return
    }
    const finished = host?.finish()
    if (host === undefined || finished === undefined || isSaved(host.view())) {
      this.leaveAnyway(id)
      return
    }
    const leaving = {}
    this.#finishing.set(id, leaving)
    void finished.then((end) => {
      if (this.#finishing.get(id) !== leaving) return
      this.#finishing.delete(id)
      if (this.#hostOf(id) !== host) return
      if (end.done) this.leaveAnyway(id)
      else ask(end.why)
    })
  }
  readonly stay = (id: string): void => {
    this.#finishing.delete(id)
    this.#workspace.leaving.put(this.#workspace.leaving.view().filter((one) => one.id !== id))
  }
  readonly leaveAnyway = (id: string): void => {
    this.stay(id)
    this.#hostOf(id)?.close()
    this.#files.delete(id)
    this.forgetKept(id)
    this.#office.drop(id)
  }
  readonly revisionOf = (id: string): number | undefined => this.#hostOf(id)?.view().revision
  readonly isUnsaved = (id: string): boolean => {
    const host = this.#hostOf(id)
    return this.#workspace.kept.view().has(id) || (host !== undefined && !isSaved(host.view()))
  }
  readonly forgetKept = (id: string): void => {
    if (this.#workspace.kept.view().has(id))
      this.#workspace.kept.put(new Map([...this.#workspace.kept.view()].filter(([of]) => of !== id)))
  }

  finishAll(): Promise<void[]> {
    return Promise.all([...this.#files.keys()].map(this.finished))
  }
  refresh(): void {
    for (const file of this.#files.values()) {
      const now = file.view()
      if (now.state === 'open') now.opened.host.refresh()
    }
  }
  clear(): void {
    for (const id of this.#files.keys()) this.#hostOf(id)?.close()
    this.#files.clear()
    this.#serverDoes.clear()
  }
  rest(): void {
    for (const [id, file] of this.#files) this.#rested(id, file)
  }
  guardWork(): void {
    if (this.#guard !== undefined) return
    this.#guard = new Lifetime()
    this.#guard.listen<WindowEventMap, 'beforeunload'>(window, 'beforeunload', (event) => {
      if ([...this.#files.keys()].some(this.isUnsaved)) event.preventDefault()
    })
  }
  #rested(id: string, file: Store<FileState<E>>): void {
    const host = this.#hostOf(id)
    void host?.finish()
    const life = new Lifetime(),
      look = (): void => {
        if (this.#activity.watching() || this.#files.get(id) !== file) {
          life.close()
          return
        }
        if (host !== undefined && !isSaved(host.view())) return
        life.close()
        host?.close()
        this.#files.delete(id)
        if (this.#files.size === 0) {
          this.#guard?.close()
          this.#guard = undefined
        }
      }
    if (host !== undefined) life.follow(host.subscribe, look)
    look()
  }
  #keep(id: string, words: readonly Kept[]): void {
    if (words.length > 0) this.#workspace.kept.put(new Map([...this.#workspace.kept.view(), [id, words]]))
  }
  #titleOf(id: string): string {
    return this.#hostOf(id)?.view().title ?? this.#workspace.library.entry(id)?.title ?? ''
  }
  #standing(id: string): Finished {
    return (
      standing({
        waiting: 0,
        unfinished: 0,
        connected: false,
        isRefused: false,
        kept: this.#workspace.kept.view().get(id) ?? [],
        says: this.#titleOf(id),
      }) ?? { done: true }
    )
  }
  #hostOf(id: string): WorkHost<HasMargin, FileKind | E> | undefined {
    const now = this.#files.get(id)?.view()
    return now?.state === 'open' ? now.opened.host : undefined
  }

  openAll(): void {
    for (const id of this.#office.view().tabs)
      if (this.file(id).view().state !== 'open') void this.#open(id, this.file(id))
  }
  async #open(id: string, file: Store<FileState<E>>): Promise<void> {
    const attempt = {},
      current = (): boolean =>
        this.#attempts.get(file) === attempt && this.#files.get(id) === file && file.view().state !== 'open'
    if (this.#attempts.has(file)) return
    this.#attempts.set(file, attempt)
    try {
      const me = await this.#workspace.session.who()
      if (me === undefined || !current()) return
      this.#activity.openedBy(me)
      const guess = this.#kinds.find((kind) => kind === this.#workspace.library.entry(id)?.kind)
      if (guess !== undefined) this.prepare(guess)
      const [about, snapshot] = await Promise.all([
        this.#workspace.calls.act('fetch', { id, what: 'outline', limit: 1 }),
        this.#workspace.wire.snapshot(id),
      ])
      const kind = this.#kinds.find((k) => k === about.type)
      const load = kind === undefined ? undefined : this.#openers[kind]
      if (kind === undefined || load === undefined)
        throw new Failure({
          reason: 'unsupported',
          message: 'This version of the page cannot show this kind of file. Reload the page',
        })
      this.#workspace.library.learn({ id, kind, title: about.title ?? snapshot.title })
      const [open, serverDoes] = await Promise.all([load(), this.#editsOf(kind, id)])
      if (!current()) return
      const recovery = await privateRecovery(
        this.#office.settings,
        this.#workspace.pages,
        me,
        () => this.#workspace.session.me,
        id,
        kind,
        snapshot,
      )
      if (!current()) return
      const { person } = me,
        opened = await open({
          wire: this.#workspace.wire,
          recovery,
          serverDoes: kind === 'pdf' ? (serverDoes ?? new Set<string>()) : serverDoes,
          toReview: this.#workspace.toReview,
          toApprove: (address, left) => {
            this.#workspace.follow(outcomeOf(address), () => undefined, left)
          },
          id,
          kind,
          snapshot: { ...snapshot, title: about.title ?? snapshot.title },
          me: { id: person.id, name: person.name, colour: person.colour, connection: '' },
          openFile: this.#office.open,
          othersChanged: () => {
            this.#office.mark(id)
          },
          kept: this.#workspace.kept.view().get(id) ?? [],
          mayLess: (words) => {
            this.#keep(id, words)
            this.again(id)
          },
          onlyReads: () => this.#workspace.session.me?.onlyReads === true,
          stopped: () => {
            void this.#workspace.session.look()
          },
          endedFor: () => {
            this.#forget(id)
          },
          placed: (place) => {
            this.#office.placed(id, place)
          },
          titled: (title) => {
            this.#workspace.library.learn({ id, kind, title })
          },
        })
      if (!current()) {
        opened.host.close()
        return
      }
      file.put({ state: 'open', opened })
      this.forgetKept(id)
      this.#toPlace(id, opened)
    } catch (error) {
      report(error, (failure) => {
        if (current()) file.put({ state: 'failed', failure: failureFrom(failure) })
      })
    } finally {
      if (this.#attempts.get(file) === attempt) this.#attempts.delete(file)
    }
  }
  #editsOf(kind: FileKind | E, id: string): Promise<ReadonlySet<string> | undefined> {
    const known =
      this.#serverDoes.get(kind) ??
      this.#workspace.wire.edits(id).catch((error: unknown) =>
        report(error, () => {
          this.#serverDoes.delete(kind)
          return undefined
        }),
      )
    this.#serverDoes.set(kind, known)
    return known
  }
  #toPlace(id: string, opened: Opened<E>): void {
    const place = this.#office.takePlace(id)
    if (place !== undefined) opened.host.goTo(place)
  }
  #forget(id: string): void {
    this.#office.unplaced(id)
    this.#workspace.papers.forget(id)
    this.#workspace.access.clear((key) => key === id)
    this.#workspace.approvals.clear()
    this.#workspace.sources.clear()
  }
}
