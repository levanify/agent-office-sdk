import type { DatabaseTrouble } from '../store/db/trouble.ts'
import { Cause, Deferred, Effect, Option, Schema } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { WorkedOut } from './worked-out.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import { draftFile } from '../store/draft-file.ts'
import { sharing } from '../store/together/sharing.ts'
import { isClash, type Transaction } from '../store/together/transaction.ts'
import { FileHistory } from './file-history.ts'
import { FilesInUse } from './files-in-use.ts'
import { nameOfFile, type FileKey, type HeldFile } from './held.ts'
import type { Served } from './open-file.ts'
import { OpenFiles } from './open-files.ts'

import {
  joined,
  strongest,
  visible,
  FileQueues,
  nameOf,
  type Agreed,
  type Asking,
  type IsOpen,
  type Opened,
  type Opener,
  type Saved,
  type Work,
  type World,
} from './requested-files.ts'
import { NeedMore, NeedsDraft, NeedsPerson, NeedsRoom, NeedsWorker, Stopped, type How, type Wanted } from './signals.ts'
export { NeedMore, NeedsPerson, NeedsDraft, type How, type Shows, type Wanted } from './signals.ts'
export type {
  World,
  About,
  Agreed,
  Opened,
  Gathered,
  Apart,
  Asking,
  Opener,
  Saved,
  IsOpen,
  Work,
} from './requested-files.ts'
const kept = 400
class Again extends Schema.TaggedError<Again>()('Again', { message: Schema.String, cause: Schema.Defect() }) {}
type Signal = NeedMore | NeedsWorker | NeedsRoom | Stopped
type Turn<T> = T | Refusal | NeedMore | NeedsWorker | NeedsRoom | Again
type Left<E> = Exclude<E, Signal> | DatabaseTrouble
const isTurn = (error: unknown): error is Signal =>
    error instanceof NeedMore ||
    error instanceof NeedsWorker ||
    error instanceof NeedsRoom ||
    error instanceof Stopped,
  leaves = <E>(error: E | Trouble): error is Left<E> => !isTurn(error),
  isSignal = (error: unknown): boolean =>
    isTurn(error) || error instanceof NeedsPerson || error instanceof NeedsDraft
export class Keeper {
  readonly world: World
  readonly #queues = new FileQueues()
  readonly #open: OpenFiles
  readonly #history: FileHistory
  readonly #saved = new Set<(saved: Saved) => void>()
  readonly #running = new Set<Deferred.Deferred<void>>()
  #isClosing = false
  #isShown: (name: string) => boolean = () => false
  constructor(world: World) {
    this.world = world
    this.#open = new OpenFiles(world.memory, (name) => this.#isShown(name))
    this.#history = new FileHistory(world.files, this.#open)
  }

  staysWhile(isShown: (name: string) => boolean): void {
    this.#isShown = isShown
  }
  follow(listen: (saved: Saved) => void): () => void {
    this.#saved.add(listen)
    return () => {
      this.#saved.delete(listen)
    }
  }
  tidy(olderThan: number): void {
    this.#open.letGo(olderThan)
    this.#open.fit()
  }
  readonly isOpen: IsOpen = (artifact, branch) => this.#open.has(artifact, branch)
  isOpenFor(person: string | undefined): IsOpen {
    return (artifact, branch) => person !== undefined && this.#open.has(artifact, branch, person)
  }
  heldAt(name: string): HeldFile | undefined {
    return this.#open.get(name)
  }
  get openFiles(): number {
    return this.#open.size
  }

  work<T, E>(
    open: Opener,
    first: readonly Wanted[],
    run: (work: Work) => Effect.Effect<T | Refusal, E>,
  ): Effect.Effect<T | Refusal, Left<E>> {
    return Effect.suspend(() => {
      if (this.#isClosing)
        return Effect.succeed(refuse('again', 'This server is stopping. Try again in a moment'))
      const ended = Deferred.makeUnsafe<void>()
      this.#running.add(ended)
      return this.#finish(open, first, run).pipe(
        Effect.ensuring(
          Effect.suspend(() => {
            this.#running.delete(ended)
            return Deferred.succeed(ended, undefined)
          }),
        ),
      )
    })
  }
  readonly close: Effect.Effect<void> = Effect.suspend(() => {
    this.#isClosing = true
    return Effect.forEach([...this.#running], (its) => Deferred.await(its), { discard: true })
  })
  #finish<T, E>(
    open: Opener,
    first: readonly Wanted[],
    run: (work: Work) => Effect.Effect<T | Refusal, E>,
  ): Effect.Effect<T | Refusal, Left<E>> {
    return Effect.gen({ self: this }, function* () {
      const apart = new WorkedOut(this.world.workshop)
      let wanted = joined(first),
        lost = 0,
        waited = 0,
        isCrowded = false
      for (;;) {
        const result: Turn<T> = yield* this.#turn(open, wanted, apart, run, isCrowded)
        if (result instanceof NeedMore) {
          const all = joined([...wanted, ...result.wanted])
          if (all.length === wanted.length && all.every((w, i) => w.how === wanted[i]?.how))
            return yield* Effect.die(
              new Error('A file was asked for again after it was opened', { cause: result }),
            )
          wanted = all
        } else if (result instanceof NeedsWorker) yield* result.go
        else if (result instanceof NeedsRoom) {
          if (isCrowded) return result.refusal
          isCrowded = ++waited > 3 || !(yield* this.#open.room(result.weight))
        } else if (!(result instanceof Again)) return result
        else if (++lost > 40)
          return yield* Effect.die(
            new Error('This could not be finished, as too much else was going on', { cause: result }),
          )
      }
    })
  }

  #turn<T, E>(
    open: Opener,
    wanted: readonly Wanted[],
    apart: WorkedOut,
    run: (work: Work) => Effect.Effect<T | Refusal, E>,
    isCrowded: boolean,
  ): Effect.Effect<Turn<T>, Left<E>> {
    return Effect.gen({ self: this }, function* () {
      const all = [...new Set(wanted.map(nameOf))].sort(),
        names = all.some((name) => this.#queues.has(name)) ? yield* visible(open, wanted) : all
      return yield* this.#queues.inTurn(names, this.#once(open, wanted, names, apart, run, isCrowded))
    })
  }
  #once<T, E>(
    open: Opener,
    wanted: readonly Wanted[],
    names: readonly string[],
    apart: WorkedOut,
    run: (work: Work) => Effect.Effect<T | Refusal, E>,
    isCrowded: boolean,
  ): Effect.Effect<Turn<T>, Left<E>> {
    return Effect.suspend(() => {
      const done: Saved[] = [],
        missed: Saved[] = [],
        afterwards: (() => void)[] = [],
        files = new FilesInUse()
      const changedNothing = (): boolean =>
          done.length > 0 && done.every((s) => s.change.recorded.edits.length === 0),
        undone = (): void => {
          for (const { held } of [...done].reverse()) held.undone()
          this.#tell(missed)
        },
        dropped = (): void => {
          for (const name of this.#open.names())
            if (names.some((n) => name.endsWith(`/${n}`))) this.#open.drop(name)
        }
      const inside = (tx: Transaction, asking: Asking) =>
        this.#prepare(tx, asking, wanted, new Set(names), apart, isCrowded, {
          did: (saved) => {
            done.push(saved)
          },
          missed: (saved) => {
            missed.push(saved)
          },
          later: (go) => {
            afterwards.push(go)
          },
          files,
        }).pipe(
          Effect.flatMap(run),
          Effect.catchIf(
            (error): error is NeedsWorker => error instanceof NeedsWorker && changedNothing(),
            (signal) => Effect.succeed(signal),
          ),
          Effect.flatMap((answer) =>
            isRefusal(answer) ? Effect.fail(new Stopped({ refusal: answer })) : Effect.succeed(answer),
          ),
        )
      return open(inside).pipe(
        Effect.map((result): Turn<T> => {
          this.#tell(missed)
          this.#tell(done)
          for (const go of afterwards) go()
          return result
        }),
        Effect.onError((cause) =>
          Effect.sync(() => {
            const failure = Option.getOrUndefined(Cause.findErrorOption(cause))
            if (isSignal(failure) || isClash(failure)) undone()
            else dropped()
          }),
        ),
        Effect.catch((error): Effect.Effect<Turn<T>, Left<E>> =>
          isTurn(error)
            ? Effect.succeed(error instanceof Stopped ? error.refusal : error)
            : isClash(error)
              ? Effect.succeed(new Again({ message: 'Somebody else was first', cause: error }))
              : leaves<E>(error)
                ? Effect.fail(error)
                : Effect.die(error),
        ),
        Effect.ensuring(
          Effect.sync(() => {
            files.leave()
          }),
        ),
      )
    })
  }

  #tell(all: readonly Saved[]): void {
    for (const saved of all) {
      saved.held.forget(kept)
      for (const listen of this.#saved) listen(saved)
    }
  }
  #prepare(
    tx: Transaction,
    asking: Asking,
    wanted: readonly Wanted[],
    queued: ReadonlySet<string>,
    apart: WorkedOut,
    isCrowded: boolean,
    keep: {
      readonly did: (saved: Saved) => void
      readonly missed: (saved: Saved) => void
      readonly later: (go: () => void) => void
      readonly files: FilesInUse
    },
  ): Effect.Effect<Work, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const files = new Map<string, Opened | Refusal>(),
        covered: string[] = [],
        hows = new Map<string, How>(),
        asked = new Map(wanted.map((w) => [nameOf(w), w])),
        everything = asking.who === undefined
      for (const w of wanted)
        hows.set(
          w.artifact,
          strongest(hows.get(w.artifact) ?? 'look', w.branch === 'main' || w.how === 'look' ? w.how : 'source'),
        )
      const shut = new Set<string>(),
        agreedBy = new Map(wanted.flatMap((w) => (w.agreedBy === undefined ? [] : [[w.artifact, w.agreedBy] as const])))
      for (const [id, how] of [...hows].sort(([a], [b]) => (a < b ? -1 : 1)))
        if (
          how !== 'look' &&
          (yield* tx.tell(how === 'save' ? artifact.hold : artifact.keepStill, {
            id,
            everything: everything || agreedBy.has(id),
          })) === 0
        )
          shut.add(id)
      for (const [name, { artifact: id, branch }] of [...asked].sort(([a], [b]) => (a < b ? -1 : 1))) {
        const row = shut.has(id) || !queued.has(name) ? undefined : yield* tx.one(artifact.one, { id })
        if (row === undefined) continue
        const who = agreedBy.get(id),
          agreed =
            who === undefined ? undefined : (yield* tx.all(sharing.readers, { artifact: id })).find((r) => r.id === who)
        if (!everything && row.role === null && agreed === undefined) continue
        const opened = yield* this.#sync(tx, asking.organisation, row, branch, keep, agreed).pipe(
          Effect.catchIf(
            (error): error is Stopped | NeedsRoom =>
              error instanceof Stopped || (isCrowded && error instanceof NeedsRoom),
            ({ refusal }) => Effect.succeed(refusal),
          ),
        )
        if (opened === undefined) continue
        files.set(name, opened)
        if (isRefusal(opened)) continue
        if (asking.who !== undefined) opened.held.openedBy(asking.who.person_id)
        if (asked.get(name)?.how !== 'save') continue
        const no = this.#open.refusalFor(opened.held)
        if (no !== undefined) files.set(name, no)
        covered.push(`${name}@${row.moved_in}@${opened.held.revision}`)
      }
      const at = (id: string, branch = 'main') => files.get(`${id}/${branch}`)
      const needed = (all: readonly Wanted[]): Effect.Effect<void, NeedMore> => {
        const missing = all.filter(
          ({ artifact: id, branch, how }) =>
            !asked.has(`${id}/${branch}`) ||
            (branch === 'main' && strongest(hows.get(id) ?? 'look', how) !== (hows.get(id) ?? 'look')),
        )
        return missing.length > 0 ? Effect.fail(new NeedMore({ wanted: missing })) : Effect.void
      }
      return {
        tx,
        asking,
        world: this.world,
        isOpen: this.isOpen,
        asked: (id, branch = 'main') => asked.has(`${id}/${branch}`),
        needed,
        covered,
        there: at,
        opened: (id, branch) => {
          const opened = at(id, branch)
          return isRefusal(opened) ? Effect.fail(new Stopped({ refusal: opened })) : Effect.succeed(opened)
        },
        file: (id, branch = 'main', how = 'look') =>
          Effect.map(needed([{ artifact: id, branch, how }]), () => {
            const found = at(id, branch)
            if (isRefusal(found)) return found
            return found === undefined || found.role === undefined ? notThere() : found
          }),
        about: (id, branch = 'main') =>
          Effect.gen({ self: this }, function* () {
            const open = at(id, branch)
            if (
              open !== undefined &&
              !isRefusal(open) &&
              open.held.revision === (open.draft?.revision ?? open.row.revision)
            )
              return asking.who !== undefined && open.role === undefined ? notThere() : open
            const row = yield* tx.one(artifact.one, { id }),
              draft = branch === 'main' ? undefined : yield* tx.one(draftFile.one, { draft: branch, artifact: id })
            if (
              row === undefined ||
              (asking.who !== undefined && row.role === null) ||
              (branch !== 'main' && draft === undefined)
            )
              return notThere()
            const type = this.#type(row)
            return isRefusal(type) ? type : { row, role: roleFrom(row.role), type, draft }
          }),
        workedOut: (name, which) => apart.done(name, which),
        apart: (name, which, gather) =>
          apart.of(name, which, gather, [asking.organisation, asking.who?.person_id ?? '']),
        newDraft: apart.newDraft,
        openNew: (id, branch) =>
          Effect.gen({ self: this }, function* () {
            this.#open.drop(nameOfFile({ organisation: asking.organisation, artifact: id, branch }))
            const row = yield* tx.one(artifact.one, { id }),
              opened = row === undefined ? undefined : yield* this.#sync(tx, asking.organisation, row, branch, keep)
            if (opened === undefined) return notThere()
            if (isRefusal(opened)) return opened
            asked.set(nameOf({ artifact: id, branch }), { artifact: id, branch, how: 'save' })
            files.set(`${id}/${branch}`, opened)
            if (branch === 'main') hows.set(id, 'save')
            return opened
          }),
        version: (opened, revision) =>
          this.#history.version(tx, opened.held.key, opened.type, opened.draft, revision, keep.files.arrives),
        reach: (held, revision) => this.#history.reach(tx, held, revision),
        did: (held, change, weight) => {
          held.done(change, weight)
          keep.did({ key: held.key, change, held })
        },
        later: keep.later,
        weigh: (id, bytes, revision) => {
          const name = nameOfFile({ organisation: asking.organisation, artifact: id, branch: 'main' }),
            held = this.#open.get(name)
          held?.weighed(this.world.types.get(held.file.type)?.weighs(bytes) ?? 0, revision)
        },
      }
    })
  }

  #type(row: Artifact): Served | Refusal {
    return (
      this.world.types.get(row.type) ??
      (row.gone && roleFrom(row.role) !== 'owner'
        ? notThere()
        : refuse('unsupported', 'This server cannot open this kind of file'))
    )
  }
  #sync(
    tx: Transaction,
    organisation: string,
    row: Artifact,
    branch: string,
    keep: { readonly missed: (saved: Saved) => void; readonly files: FilesInUse },
    agreed?: Agreed & { readonly role: number },
  ): Effect.Effect<Opened | Refusal | undefined, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const key: FileKey = { organisation, artifact: row.id, branch },
        name = nameOfFile(key)
      const draft = branch === 'main' ? undefined : yield* tx.one(draftFile.one, { draft: branch, artifact: row.id })
      if (branch !== 'main' && draft === undefined) return undefined
      const type = this.#type(row)
      if (isRefusal(type)) return type
      const target = draft?.revision ?? row.revision
      let held = this.#open.get(name)
      if (held !== undefined && held.revision > target) {
        this.#open.drop(name)
        held = undefined
      }
      if (held === undefined) {
        const from = draft === undefined ? row.revision : 0
        held = yield* this.#history.version(tx, key, type, draft, from, keep.files.arrives)
        this.#open.keep(held)
      }
      keep.files.uses(held)
      const its = held,
        missed = yield* this.#history.between(tx, key, held.revision, target)
      if (missed.length > 0) this.#open.drop(name)
      for (const change of missed) held.catchUp(change)
      if (missed.length > 0) this.#open.keep(held)
      for (const { change } of missed) keep.missed({ key, change, held: its })
      if (held.revision !== target) {
        this.#open.drop(name)
        throw new Error(`The history of ${row.id} has a gap`)
      }
      held.use(this.world.now().getTime())
      return { row, role: roleFrom(agreed?.role ?? row.role), held, type, draft, agreed }
    })
  }
}
