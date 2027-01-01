import { Effect } from 'effect'
import { fileKinds, type ArtifactKind, type FileKind } from '@office/core'
import { Lifetime, type Kept } from '@office/draw/editor'
import { begin, OneAtATime, onceUntilItFails } from '@office/draw/editor/effect'
import type { HasMargin } from '@office/draw'
import { Failure } from './failure.ts'
import type { WorkHost } from './file-connection.ts'
import type { Connection } from './connection.ts'
import { outcomeOf, type Extension } from './library.ts'
import type { Office } from './office.ts'
import { settled, type Work } from './page-runner.ts'
import type { Me } from './person-pages.ts'
import type { FileState, OpenerOf, Opened, OpenParts, Openers } from './opened-file.ts'
import type { Snapshot } from './wire.ts'
import { isSaved, standing, type Finished } from './standing.ts'
import type { Recovery } from './edit-journal.ts'
import { privateRecovery } from './recovery-policy.ts'
import { Store } from './store.ts'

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
  readonly #attempts = new Map<Store<FileState<E>>, OneAtATime>()
  readonly #files = new Map<string, Store<FileState<E>>>()
  readonly #finishing = new Map<string, object>()
  readonly #serverDoes = new Map<ArtifactKind, Work<ReadonlySet<string>>>()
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
    else if (this.#activity.watching()) this.#open(id, file)
  }
  readonly offered = (id: string): void => {
    if (this.#workspace.library.entry(id) === undefined)
      begin(
        Effect.ignore(
          Effect.map(this.#workspace.calls.act('fetch', { id, what: 'outline', limit: 1 }), ({ type, title = '' }) => {
            const kind = this.#kinds.find((k) => k === type)
            if (kind !== undefined) this.#workspace.library.learn({ id, kind, title })
          }),
        ),
      )
  }
  readonly again = (id: string): void => {
    const file = this.#files.get(id)
    if (file === undefined) return
    this.#stopOpening(file)
    this.#hostOf(id)?.close()
    this.#workspace.papers.forget(id)
    file.put({ state: 'opening' })
    this.#open(id, file)
  }
  readonly prepare = (requested: ArtifactKind): void => {
    const kind = this.#kinds.find((item) => item === requested)
    if (kind === undefined) return
    const opener: Work<OpenerOf<E>> = this.#openers[kind]
    begin(Effect.ignore(opener))
  }
  readonly handOver = (id: string): void => {
    const host = this.#hostOf(id)
    if (host !== undefined) void host.finish()
  }
  readonly #finishOf = (id: string): Effect.Effect<Finished> => {
    const host = this.#hostOf(id)
    return host === undefined ? Effect.succeed(this.#standing(id)) : Effect.promise(() => host.finish())
  }
  readonly finished = (id: string): Work =>
    Effect.suspend(() =>
      Effect.flatMap(this.#finishOf(id), (end) =>
        end.done ? Effect.void : Effect.fail(new Failure({ reason: 'unsaved', message: end.why })),
      ),
    )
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
    const finishes = host?.finish(),
      finished = finishes === undefined ? undefined : Effect.promise(() => finishes)
    if (host === undefined || finished === undefined || isSaved(host.view())) {
      this.leaveAnyway(id)
      return
    }
    const leaving = {}
    this.#finishing.set(id, leaving)
    begin(
      Effect.map(finished, (end) => {
        if (this.#finishing.get(id) !== leaving) return
        this.#finishing.delete(id)
        if (this.#hostOf(id) !== host) return
        if (end.done) this.leaveAnyway(id)
        else ask(end.why)
      }),
    )
  }
  readonly stay = (id: string): void => {
    this.#finishing.delete(id)
    this.#workspace.leaving.put(this.#workspace.leaving.view().filter((one) => one.id !== id))
  }
  readonly leaveAnyway = (id: string): void => {
    this.stay(id)
    this.#hostOf(id)?.close()
    this.#remove(id)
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

  readonly finishAll: Work = Effect.suspend(() => {
    const ids = [...this.#files.keys()]
    for (const id of ids) this.handOver(id)
    return Effect.forEach(ids, this.finished, { concurrency: 'unbounded', discard: true })
  })
  refresh(): void {
    for (const file of this.#files.values()) {
      const now = file.view()
      if (now.state === 'open') now.opened.host.refresh()
    }
  }
  clear(): void {
    for (const [id, file] of this.#files) {
      this.#stopOpening(file)
      this.#hostOf(id)?.close()
    }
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
    if (host !== undefined) void host.finish()
    const life = new Lifetime(),
      look = (): void => {
        if (this.#activity.watching() || this.#files.get(id) !== file) {
          life.close()
          return
        }
        if (host !== undefined && !isSaved(host.view())) return
        life.close()
        host?.close()
        this.#remove(id)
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
    for (const id of this.#office.view().tabs) if (this.file(id).view().state !== 'open') this.#open(id, this.file(id))
  }
  #remove(id: string): void {
    const file = this.#files.get(id)
    if (file !== undefined) this.#stopOpening(file)
    this.#files.delete(id)
  }
  #stopOpening(file: Store<FileState<E>>): void {
    const attempt = this.#attempts.get(file)
    this.#attempts.delete(file)
    attempt?.stop()
  }
  #open(id: string, file: Store<FileState<E>>): void {
    if (this.#attempts.has(file)) return
    const attempt = new OneAtATime(),
      current = (): boolean => this.#attempts.get(file) === attempt && this.#files.get(id) === file
    this.#attempts.set(file, attempt)
    attempt.start(
      settled(this.#reach(id, file, current)).pipe(
        Effect.catchTag('Failure', (failure) =>
          Effect.sync(() => {
            if (current()) file.put({ state: 'failed', failure })
          }),
        ),
        Effect.ensuring(
          Effect.sync(() => {
            if (this.#attempts.get(file) === attempt) this.#attempts.delete(file)
          }),
        ),
      ),
    )
  }
  #reach(id: string, file: Store<FileState<E>>, current: () => boolean): Work {
    return Effect.gen({ self: this }, function* () {
      const me = yield* this.#workspace.session.who
      if (me === undefined) return
      this.#activity.openedBy(me)
      const guess = this.#kinds.find((kind) => kind === this.#workspace.library.entry(id)?.kind)
      if (guess !== undefined) this.prepare(guess)
      const [about, snapshot] = yield* Effect.all(
        [this.#workspace.calls.act('fetch', { id, what: 'outline', limit: 1 }), this.#workspace.wire.snapshot(id)],
        { concurrency: 'unbounded' },
      )
      const kind = this.#kinds.find((k) => k === about.type)
      if (kind === undefined)
        return yield* Effect.fail(
          new Failure({
            reason: 'unsupported',
            message: 'This version of the page cannot show this kind of file. Reload the page',
          }),
        )
      const title = about.title ?? snapshot.title
      this.#workspace.library.learn({ id, kind, title })
      const opener: Work<OpenerOf<E>> = this.#openers[kind]
      const [open, serverDoes] = yield* Effect.all([opener, this.#editsOf(kind, id)], {
        concurrency: 'unbounded',
      })
      const recovery = yield* privateRecovery(
        this.#office.settings,
        this.#workspace.pages,
        me,
        () => this.#workspace.session.me,
        id,
        kind,
        snapshot,
      )
      const parts = this.#partsFor(id, kind, me, { ...snapshot, title }, recovery, serverDoes)
      yield* Effect.uninterruptible(
        Effect.map(open(parts), (opened) => {
          if (!current()) {
            opened.host.close()
            return
          }
          file.put({ state: 'open', opened })
          this.forgetKept(id)
          this.#toPlace(id, opened)
        }),
      )
    })
  }
  #partsFor(
    id: string,
    kind: FileKind | E,
    { person }: Me,
    snapshot: Snapshot,
    recovery: Recovery | undefined,
    serverDoes: ReadonlySet<string> | undefined,
  ): OpenParts<E> {
    return {
      wire: this.#workspace.wire,
      recovery,
      serverDoes: kind === 'pdf' ? (serverDoes ?? new Set<string>()) : serverDoes,
      toReview: this.#workspace.toReview,
      toApprove: (address, left) => {
        this.#workspace.follow(outcomeOf(address), () => undefined, left)
      },
      id,
      kind,
      snapshot,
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
        begin(this.#workspace.session.look)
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
    }
  }
  #editsOf(kind: FileKind | E, id: string): Effect.Effect<ReadonlySet<string> | undefined> {
    const forget = Effect.sync(() => {
      this.#serverDoes.delete(kind)
    })
    const known =
      this.#serverDoes.get(kind) ?? onceUntilItFails(Effect.tapError(this.#workspace.wire.edits(id), () => forget))
    this.#serverDoes.set(kind, known)
    return Effect.catchTag(known, 'Failure', () => Effect.undefined)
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
