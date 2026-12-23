import { NeedsWorker, WorkedOut } from './worked-out.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import { draftFile } from '../store/draft-file.ts'
import { sharing } from '../store/together/sharing.ts'
import { isClash, type Transaction } from '../store/together/transaction.ts'
import { FileHistory } from './file-history.ts'
import { nameOfFile, type FileKey, type HeldFile } from './held.ts'
import type { Served } from './open-file.ts'
import { NeedsRoom, noRoom, OpenFiles, type Admitted } from './open-files.ts'

import {
  joined,
  strongest,
  visible,
  FileQueues,
  nameOf,
  NeedMore,
  NeedsDraft,
  NeedsPerson,
  Stopped,
  type Agreed,
  type Asking,
  type How,
  type IsOpen,
  type Opened,
  type Opener,
  type Saved,
  type Wanted,
  type Work,
  type World,
} from './requested-files.ts'
export { NeedMore, NeedsPerson, NeedsDraft } from './requested-files.ts'
export type {
  World,
  How,
  Wanted,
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
  Shows,
} from './requested-files.ts'
const kept = 400
export class Keeper {
  readonly world: World
  readonly #queues = new FileQueues()
  readonly #open: OpenFiles
  readonly #history: FileHistory
  readonly #saved = new Set<(saved: Saved) => void>()
  readonly #running = new Set<Promise<unknown>>()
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
  readonly isOpen = (artifact: string, branch: string): boolean => {
    for (const { key } of this.#open.all()) if (key.artifact === artifact && key.branch === branch) return true
    return false
  }
  isOpenFor(person: string | undefined): IsOpen {
    return (artifact, branch) =>
      person !== undefined &&
      this.#open
        .all()
        .some((held) => held.key.artifact === artifact && held.key.branch === branch && held.wasOpenedBy(person))
  }
  heldAt(name: string): HeldFile | undefined {
    return this.#open.get(name)
  }
  get openFiles(): number {
    return this.#open.size
  }

  async work<T>(
    open: Opener,
    first: readonly Wanted[],
    run: (work: Work) => Promise<T | Refusal>,
  ): Promise<T | Refusal> {
    if (this.#isClosing) return refuse('again', 'This server is stopping. Try again in a moment')
    const its = this.#finish(open, first, run)
    this.#running.add(its)
    try {
      return await its
    } finally {
      this.#running.delete(its)
    }
  }
  async close(): Promise<void> {
    this.#isClosing = true
    await Promise.allSettled(this.#running)
  }
  async #finish<T>(
    open: Opener,
    first: readonly Wanted[],
    run: (work: Work) => Promise<T | Refusal>,
  ): Promise<T | Refusal> {
    const apart = new WorkedOut(this.world.workshop)
    let wanted = joined(first),
      lost = 0,
      waited = 0,
      isCrowded = false
    for (;;) {
      const result: T | Refusal | NeedMore | NeedsWorker | NeedsRoom | Again = await this.#turn(
        open,
        wanted,
        apart,
        run,
        isCrowded,
      )
      if (result instanceof NeedMore) {
        const all = joined([...wanted, ...result.wanted])
        if (all.length === wanted.length && all.every((w, i) => w.how === wanted[i]?.how))
          throw new Error('A file was asked for again after it was opened', { cause: result })
        wanted = all
      } else if (result instanceof NeedsWorker) await result.go()
      else if (result instanceof NeedsRoom) {
        if (isCrowded) return noRoom()
        isCrowded = ++waited > 3 || !(await this.#open.room(result.weight))
      } else if (!(result instanceof Again)) return result
      else if (++lost > 40)
        throw new Error('This could not be finished, as too much else was going on', { cause: result })
    }
  }

  async #turn<T>(
    open: Opener,
    wanted: readonly Wanted[],
    apart: WorkedOut,
    run: (work: Work) => Promise<T | Refusal>,
    isCrowded: boolean,
  ): Promise<T | Refusal | NeedMore | NeedsWorker | NeedsRoom | Again> {
    const all = [...new Set(wanted.map(nameOf))].sort(),
      names = all.some((name) => this.#queues.has(name)) ? await visible(open, wanted) : all,
      release = await this.#queues.enter(names)
    const done: Saved[] = [],
      missed: Saved[] = [],
      afterwards: (() => void)[] = [],
      coming: Admitted[] = [],
      using = new Set<HeldFile>()
    try {
      const result = await open(async (tx, asking) => {
        const answer = await run(
          await this.#prepare(tx, asking, wanted, new Set(names), apart, isCrowded, {
            did: (saved) => {
              done.push(saved)
            },
            missed: (saved) => {
              missed.push(saved)
            },
            later: (go) => {
              afterwards.push(go)
            },
            arrives: (one) => {
              coming.push(one)
            },
            uses: (held) => {
              if (!using.has(held)) held.enters()
              using.add(held)
            },
          }),
        ).catch((error: unknown) => {
          if (
            error instanceof NeedsWorker &&
            done.length > 0 &&
            done.every((s) => s.change.recorded.edits.length === 0)
          )
            return error
          throw error
        })
        if (isRefusal(answer)) throw new Stopped(answer)
        return answer
      })
      this.#tell(missed)
      this.#tell(done)
      for (const go of afterwards) go()
      return result
    } catch (error) {
      if (
        error instanceof Stopped ||
        error instanceof NeedMore ||
        error instanceof NeedsWorker ||
        error instanceof NeedsRoom ||
        error instanceof NeedsPerson ||
        error instanceof NeedsDraft ||
        isClash(error)
      ) {
        for (const { held } of [...done].reverse()) held.undone()
        this.#tell(missed)
        if (error instanceof NeedsPerson || error instanceof NeedsDraft) throw error
        return error instanceof Stopped
          ? error.refusal
          : error instanceof NeedMore || error instanceof NeedsWorker || error instanceof NeedsRoom
            ? error
            : new Again('Somebody else was first', { cause: error })
      }
      for (const name of this.#open.names()) if (names.some((n) => name.endsWith(`/${n}`))) this.#open.drop(name)
      throw error
    } finally {
      for (const { leaves } of coming) leaves()
      for (const held of using) held.leaves()
      release()
    }
  }

  #tell(all: readonly Saved[]): void {
    for (const saved of all) {
      saved.held.forget(kept)
      for (const listen of this.#saved) listen(saved)
    }
  }
  async #prepare(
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
      readonly arrives: (one: Admitted) => void
      readonly uses: (held: HeldFile) => void
    },
  ): Promise<Work> {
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
        (await tx.tell(how === 'save' ? artifact.hold : artifact.keepStill, {
          id,
          everything: everything || agreedBy.has(id),
        })) === 0
      )
        shut.add(id)
    for (const [name, { artifact: id, branch }] of [...asked].sort(([a], [b]) => (a < b ? -1 : 1))) {
      const row = shut.has(id) || !queued.has(name) ? undefined : await tx.one(artifact.one, { id })
      if (row === undefined) continue
      const who = agreedBy.get(id),
        agreed =
          who === undefined ? undefined : (await tx.all(sharing.readers, { artifact: id })).find((r) => r.id === who)
      if (!everything && row.role === null && agreed === undefined) continue
      const opened = await this.#sync(tx, asking.organisation, row, branch, keep, agreed).catch((error: unknown) => {
        if (error instanceof Stopped) return error.refusal
        if (isCrowded && error instanceof NeedsRoom) return noRoom()
        throw error
      })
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
    const needed = (all: readonly Wanted[]): void => {
      const missing = all.filter(
        ({ artifact: id, branch, how }) =>
          !asked.has(`${id}/${branch}`) ||
          (branch === 'main' && strongest(hows.get(id) ?? 'look', how) !== (hows.get(id) ?? 'look')),
      )
      if (missing.length > 0) throw new NeedMore(missing)
    }
    return {
      tx,
      asking,
      world: this.world,
      isOpen: this.isOpen,
      asked: (id, branch = 'main') => asked.has(`${id}/${branch}`),
      needed,
      covered,
      opened: (id, branch) => {
        const opened = at(id, branch)
        if (isRefusal(opened)) throw new Stopped(opened)
        return opened
      },
      file: (id, branch = 'main', how = 'look') => {
        needed([{ artifact: id, branch, how }])
        const found = at(id, branch)
        if (isRefusal(found)) return found
        return found === undefined || found.role === undefined ? notThere() : found
      },
      about: async (id, branch = 'main') => {
        const open = at(id, branch)
        if (open !== undefined && !isRefusal(open) && open.held.revision === (open.draft?.revision ?? open.row.revision))
          return asking.who !== undefined && open.role === undefined ? notThere() : open
        const row = await tx.one(artifact.one, { id }),
          draft = branch === 'main' ? undefined : await tx.one(draftFile.one, { draft: branch, artifact: id })
        if (
          row === undefined ||
          (asking.who !== undefined && row.role === null) ||
          (branch !== 'main' && draft === undefined)
        )
          return notThere()
        const type = this.#type(row)
        return isRefusal(type) ? type : { row, role: roleFrom(row.role), type, draft }
      },
      workedOut: (name, which) => apart.done(name, which),
      apart: (name, which, gather) => apart.of(name, which, gather, [asking.organisation, asking.who?.person_id ?? '']),
      newDraft: apart.newDraft,
      openNew: async (id, branch) => {
        this.#open.drop(nameOfFile({ organisation: asking.organisation, artifact: id, branch }))
        const row = await tx.one(artifact.one, { id }),
          opened = row === undefined ? undefined : await this.#sync(tx, asking.organisation, row, branch, keep)
        if (opened === undefined) return notThere()
        if (isRefusal(opened)) return opened
        asked.set(nameOf({ artifact: id, branch }), { artifact: id, branch, how: 'save' })
        files.set(`${id}/${branch}`, opened)
        if (branch === 'main') hows.set(id, 'save')
        return opened
      },
      version: (opened, revision) =>
        this.#history.version(tx, opened.held.key, opened.type, opened.draft, revision, keep.arrives),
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
  }

  #type(row: Artifact): Served | Refusal {
    return (
      this.world.types.get(row.type) ??
      (row.gone && roleFrom(row.role) !== 'owner'
        ? notThere()
        : refuse('unsupported', 'This server cannot open this kind of file'))
    )
  }
  async #sync(
    tx: Transaction,
    organisation: string,
    row: Artifact,
    branch: string,
    {
      missed: tell,
      arrives,
      uses,
    }: {
      readonly missed: (saved: Saved) => void
      readonly arrives: (one: Admitted) => void
      readonly uses: (held: HeldFile) => void
    },
    agreed?: Agreed & { readonly role: number },
  ): Promise<Opened | Refusal | undefined> {
    const key: FileKey = { organisation, artifact: row.id, branch },
      name = nameOfFile(key)
    const draft = branch === 'main' ? undefined : await tx.one(draftFile.one, { draft: branch, artifact: row.id })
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
      held = await this.#history.version(tx, key, type, draft, draft === undefined ? row.revision : 0, arrives)
      this.#open.keep(held)
    }
    uses(held)
    const its = held,
      missed = await this.#history.between(tx, key, held.revision, target)
    if (missed.length > 0) this.#open.drop(name)
    for (const change of missed) held.catchUp(change)
    if (missed.length > 0) this.#open.keep(held)
    for (const { change } of missed) tell({ key, change, held: its })
    if (held.revision !== target) {
      this.#open.drop(name)
      throw new Error(`The history of ${row.id} has a gap`)
    }
    held.use(this.world.now().getTime())
    return { row, role: roleFrom(agreed?.role ?? row.role), held, type, draft, agreed }
  }
}
class Again extends Error {}
