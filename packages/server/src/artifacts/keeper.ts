import { isRefusal, refuse, type Change, type Refusal } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import { change as changes } from '../store/change.ts'
import { draftFile, type DraftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { sharing } from '../store/together/sharing.ts'
import { isClash, type Transaction } from '../store/together/transaction.ts'
import { changeFrom, HeldFile, nameOfFile, type FileKey } from './held.ts'
import type { Served } from './open-file.ts'
import {
  Again,
  NeedMore,
  NeedsWorker,
  NeedsPerson,
  NeedsDraft,
  Stopped,
  finish,
  nameOf,
  strongest,
  type WorkedOut,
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
} from './pending-work.ts'
export type * from './pending-work.ts'
export { NeedMore, NeedsPerson, NeedsDraft }
const kept = 400

export class Keeper {
  readonly world: World
  readonly #open = new Map<string, HeldFile>()
  readonly #queues = new Map<string, Promise<void>>()
  readonly #saved = new Set<(saved: Saved) => void>()
  readonly #running = new Set<Promise<unknown>>()
  #isClosing = false
  constructor(world: World) {
    this.world = world
  }

  follow(listen: (saved: Saved) => void): () => void {
    this.#saved.add(listen)
    return () => {
      this.#saved.delete(listen)
    }
  }
  tidy(olderThan: number, stays: (name: string) => boolean): void {
    for (const [name, held] of this.#open)
      if (held.usedAt < olderThan && !this.#queues.has(name) && !stays(name)) this.#open.delete(name)
  }
  readonly isOpen = (artifact: string, branch: string): boolean => {
    for (const { key } of this.#open.values()) if (key.artifact === artifact && key.branch === branch) return true
    return false
  }
  isOpenFor(person: string | undefined): IsOpen {
    return (artifact, branch) =>
      person !== undefined &&
      [...this.#open.values()].some(
        (held) => held.key.artifact === artifact && held.key.branch === branch && held.wasOpenedBy(person),
      )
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
    const its = finish<T>(this.world.workshop, first, (wanted, apart) => this.#turn(open, wanted, apart, run))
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
  async #turn<T>(
    open: Opener,
    wanted: readonly Wanted[],
    apart: WorkedOut,
    run: (work: Work) => Promise<T | Refusal>,
  ): Promise<T | Refusal | NeedMore | NeedsWorker | Again> {
    const all = [...new Set(wanted.map(nameOf))].sort(),
      names = all.some((name) => this.#queues.has(name)) ? await this.#visible(open, wanted) : all,
      release = await this.#queue(names)
    const done: Saved[] = [],
      missed: Saved[] = [],
      afterwards: (() => void)[] = []
    try {
      const result = await open(async (tx, asking) => {
        const answer = await run(
          await this.#prepare(tx, asking, wanted, new Set(names), apart, {
            did: (saved) => {
              done.push(saved)
            },
            missed: (saved) => {
              missed.push(saved)
            },
            later: (go) => {
              afterwards.push(go)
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
        error instanceof NeedsPerson ||
        error instanceof NeedsDraft ||
        isClash(error)
      ) {
        for (const { held } of [...done].reverse()) held.undone()
        this.#tell(missed)
        if (error instanceof NeedsPerson || error instanceof NeedsDraft) throw error
        return error instanceof Stopped
          ? error.refusal
          : error instanceof NeedMore || error instanceof NeedsWorker
            ? error
            : new Again('Somebody else was first', { cause: error })
      }
      for (const name of this.#open.keys()) if (names.some((n) => name.endsWith(`/${n}`))) this.#open.delete(name)
      throw error
    } finally {
      release()
    }
  }

  #tell(all: readonly Saved[]): void {
    for (const saved of all) {
      saved.held.forget(kept)
      for (const listen of this.#saved) listen(saved)
    }
  }
  async #visible(open: Opener, wanted: readonly Wanted[]): Promise<readonly string[]> {
    const roles = new Map<string, number | null>()
    const isSystem = await open(async (tx, { who }) => {
      for (const { artifact: id } of wanted) roles.set(id, (await tx.one(artifact.one, { id }))?.role ?? null)
      return who === undefined
    })
    return [
      ...new Set(
        wanted.filter((w) => isSystem || w.agreedBy !== undefined || roles.get(w.artifact) !== null).map(nameOf),
      ),
    ].sort()
  }
  async #queue(names: readonly string[]): Promise<() => void> {
    const releases: (() => void)[] = []
    for (const name of names) {
      const before = this.#queues.get(name)
      const mine = Promise.withResolvers<undefined>(),
        tail = mine.promise.then(() => undefined)
      this.#queues.set(name, tail)
      releases.push(() => {
        if (this.#queues.get(name) === tail) this.#queues.delete(name)
        mine.resolve(undefined)
      })
      if (before !== undefined) await before
    }
    return () => {
      for (const release of releases) release()
    }
  }

  async #prepare(
    tx: Transaction,
    asking: Asking,
    wanted: readonly Wanted[],
    queued: ReadonlySet<string>,
    apart: WorkedOut,
    keep: {
      readonly did: (saved: Saved) => void
      readonly missed: (saved: Saved) => void
      readonly later: (go: () => void) => void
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
      const opened = await this.#sync(tx, asking.organisation, row, branch, keep.missed, agreed)
      if (opened === undefined) continue
      files.set(name, opened)
      if (isRefusal(opened)) continue
      if (asking.who !== undefined) opened.held.openedBy(asking.who.person_id)
      if (asked.get(name)?.how === 'save') covered.push(`${name}@${row.moved_in}@${opened.held.revision}`)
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
        if (isRefusal(open)) return open
        if (open !== undefined && open.held.revision === (open.draft?.revision ?? open.row.revision))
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
        this.#open.delete(nameOfFile({ organisation: asking.organisation, artifact: id, branch }))
        const row = await tx.one(artifact.one, { id }),
          opened = row === undefined ? undefined : await this.#sync(tx, asking.organisation, row, branch, keep.missed)
        if (opened === undefined) return notThere()
        if (isRefusal(opened)) return opened
        asked.set(nameOf({ artifact: id, branch }), { artifact: id, branch, how: 'save' })
        files.set(`${id}/${branch}`, opened)
        if (branch === 'main') hows.set(id, 'save')
        return opened
      },
      version: (opened, revision) => this.#version(tx, opened.held.key, opened.type, opened.draft, revision),
      reach: (held, revision) => this.#reach(tx, held, revision),
      did: (held, change) => {
        held.done(change)
        keep.did({ key: held.key, change, held })
      },
      later: keep.later,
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
    tell: (saved: Saved) => void,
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
      this.#open.delete(name)
      held = undefined
    }
    if (held === undefined) {
      held = await this.#version(tx, key, type, draft, draft === undefined ? row.revision : 0)
      this.#open.set(name, held)
    }
    const its = held,
      missed = await this.#changes(tx, key, held.revision, target)
    if (missed.length > 0) this.#open.delete(name)
    for (const change of missed) held.catchUp(change)
    if (missed.length > 0) this.#open.set(name, held)
    for (const change of missed) tell({ key, change, held: its })
    if (held.revision !== target) {
      this.#open.delete(name)
      throw new Error(`The history of ${row.id} has a gap`)
    }
    held.use(this.world.now().getTime())
    return { row, role: roleFrom(agreed?.role ?? row.role), held, type, draft, agreed }
  }
  async #version(
    tx: Transaction,
    key: FileKey,
    type: Served,
    draft: DraftFile | undefined,
    revision: number,
  ): Promise<HeldFile> {
    if (draft !== undefined) {
      const began = await this.#version(tx, { ...key, branch: 'main' }, type, undefined, draft.began_at),
        its = new HeldFile(key, began.file, 0)
      for (const change of await this.#changes(tx, key, 0, revision)) its.catchUp(change)
      return its
    }
    const from = await tx.one(snapshot.before, { artifact: key.artifact, revision })
    if (from === undefined) throw new Error(`${key.artifact} has no saved file`)
    const held = new HeldFile(key, type.open(await this.world.files.get(key.organisation, from.path)), from.revision)
    for (const change of await this.#changes(tx, key, from.revision, revision)) held.catchUp(change)
    return held
  }
  async #changes(tx: Transaction, key: FileKey, after: number, to: number): Promise<readonly Change[]> {
    if (after >= to) return []
    const rows = await tx.all(changes.between, { artifact: key.artifact, branch: key.branch, after, to })
    const names = new Map(
      (await tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [p.id, p.name]),
    )
    return rows.map((row) => changeFrom(row, names))
  }
  async #reach(tx: Transaction, held: HeldFile, revision: number): Promise<void> {
    if (revision < held.oldest) held.remember(await this.#changes(tx, held.key, revision, held.oldest))
  }
}
