import { isRefusal, type Change, type Refusal, type Role } from '@office/core'
import { notThere, roleFrom } from '../access/roles.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import { change as changes } from '../store/change.ts'
import { draftFile, type DraftFile } from '../store/draft-file.ts'
import { person } from '../store/person.ts'
import { snapshot } from '../store/snapshot.ts'
import { isClash, type Entered, type FileStore, type Transaction } from '../store/together/transaction.ts'
import { changeFrom, HeldFile, nameOfFile, type FileKey } from './held.ts'
import type { Registry, Served } from './open-file.ts'

export interface World {
  readonly types: Registry
  readonly files: FileStore
  readonly server: string
  readonly now: () => Date
  readonly report: (error: unknown) => void
}
export type How = 'save' | 'source' | 'look'
export interface Wanted { readonly artifact: string; readonly branch: string; readonly how: How }
export interface Opened { readonly row: Artifact; readonly role: Role | undefined; readonly held: HeldFile; readonly type: Served; readonly draft: DraftFile | undefined }
export interface Asking { readonly organisation: string; readonly who: Entered | undefined }
export type Opener = <T>(run: (tx: Transaction, asking: Asking) => Promise<T>) => Promise<T>
export interface Saved { readonly key: FileKey; readonly change: Change; readonly held: HeldFile }
export interface Work {
  readonly tx: Transaction
  readonly asking: Asking
  readonly world: World
  readonly file: (id: string, branch?: string, how?: How) => Opened | Refusal
  readonly opened: (id: string, branch?: string) => Opened | undefined
  readonly asked: (id: string) => boolean
  readonly openNew: (id: string, branch: string) => Promise<Opened | Refusal>
  readonly version: (opened: Opened, revision: number) => Promise<HeldFile>
  readonly reach: (held: HeldFile, revision: number) => Promise<void>
  readonly did: (held: HeldFile, change: Change) => void
  readonly later: (run: () => void) => void
}
export class NeedMore extends Error {
  readonly wanted: readonly Wanted[]
  constructor(wanted: readonly Wanted[]) { super('More files are needed'); this.wanted = wanted }
}
export interface Shows { readonly says: string; readonly items: readonly { readonly name: string; readonly detail: string }[] }
export class NeedsPerson extends Error {
  readonly shows: Shows
  readonly based: string
  constructor(shows: Shows, based: string) { super('A person has to say yes first'); this.shows = shows; this.based = based }
}
class Stopped extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) { super(refusal.message); this.refusal = refusal }
}
const strongest = (a: How, b: How): How => (a === 'save' || b === 'save' ? 'save' : a === 'source' || b === 'source' ? 'source' : 'look')
const kept = 400

export class Keeper {
  readonly world: World
  readonly #open = new Map<string, HeldFile>()
  readonly #queues = new Map<string, Promise<void>>()
  readonly #saved = new Set<(saved: Saved) => void>()
  constructor(world: World) { this.world = world }

  follow(listen: (saved: Saved) => void): () => void { this.#saved.add(listen); return () => { this.#saved.delete(listen) } }
  tidy(olderThan: number, stays: (name: string) => boolean): void {
    for (const [name, held] of this.#open) if (held.usedAt < olderThan && !this.#queues.has(name) && !stays(name)) this.#open.delete(name)
  }
  heldAt(name: string): HeldFile | undefined { return this.#open.get(name) }
  get openFiles(): number { return this.#open.size }

  async work<T>(open: Opener, first: readonly Wanted[], run: (work: Work) => Promise<T | Refusal>): Promise<T | Refusal> {
    let wanted = first
    for (let turn = 0; ; turn++) {
      const result = await this.#turn(open, wanted, run)
      if (!(result instanceof NeedMore) && !(result instanceof Again)) return result
      if (turn > 40) throw new Error('This could not be finished, as too much else was going on', { cause: result })
      if (result instanceof NeedMore) wanted = [...wanted, ...result.wanted]
    }
  }

  async #turn<T>(open: Opener, wanted: readonly Wanted[], run: (work: Work) => Promise<T | Refusal>): Promise<T | Refusal | NeedMore | Again> {
    const names = [...new Set(wanted.map((w) => `${w.artifact}/${w.branch}`))].sort(), release = await this.#queue(names)
    const done: Saved[] = [], afterwards: (() => void)[] = []
    try {
      const result = await open(async (tx, asking) => {
        const answer = await run(await this.#prepare(tx, asking, wanted, { did: (saved) => { done.push(saved) }, later: (go) => { afterwards.push(go) } }))
        if (isRefusal(answer)) throw new Stopped(answer)
        return answer
      })
      for (const saved of done) { saved.held.forget(kept); for (const listen of this.#saved) listen(saved) }
      for (const go of afterwards) go()
      return result
    } catch (error) {
      if (error instanceof Stopped || error instanceof NeedMore || error instanceof NeedsPerson || isClash(error)) {
        for (const { held } of [...done].reverse()) held.undone()
        if (error instanceof NeedsPerson) throw error
        return error instanceof Stopped ? error.refusal : error instanceof NeedMore ? error : new Again('Somebody else was first', { cause: error })
      }
      for (const name of this.#open.keys()) if (names.some((n) => name.endsWith(`/${n}`))) this.#open.delete(name)
      throw error
    } finally { release() }
  }

  async #queue(names: readonly string[]): Promise<() => void> {
    const releases: (() => void)[] = []
    for (const name of names) {
      const before = this.#queues.get(name)
      const mine = Promise.withResolvers<undefined>(), tail = mine.promise.then(() => undefined)
      this.#queues.set(name, tail)
      releases.push(() => { if (this.#queues.get(name) === tail) this.#queues.delete(name); mine.resolve(undefined) })
      if (before !== undefined) await before
    }
    return () => { for (const release of releases) release() }
  }

  async #prepare(tx: Transaction, asking: Asking, wanted: readonly Wanted[], keep: { readonly did: (saved: Saved) => void; readonly later: (go: () => void) => void }): Promise<Work> {
    const files = new Map<string, Opened>(), hows = new Map<string, How>(), asked = new Set<string>()
    for (const w of wanted) { hows.set(w.artifact, strongest(hows.get(w.artifact) ?? 'look', w.branch === 'main' || w.how === 'look' ? w.how : 'source')); asked.add(`${w.artifact}/${w.branch}`) }
    for (const [id, how] of [...hows].sort(([a], [b]) => (a < b ? -1 : 1))) if (how !== 'look') await tx.tell(how === 'save' ? artifact.hold : artifact.keepStill, { id })
    for (const name of [...asked].sort()) {
      const [id = '', branch = 'main'] = name.split('/')
      const row = await tx.one(artifact.one, { id })
      if (row === undefined) continue
      const opened = await this.#sync(tx, asking.organisation, row, branch)
      if (opened !== undefined) files.set(name, opened)
    }
    const at = (id: string, branch = 'main'): Opened | undefined => files.get(`${id}/${branch}`)
    return {
      tx, asking, world: this.world, opened: at, asked: (id) => asked.has(`${id}/main`),
      file: (id, branch = 'main', how = 'look') => {
        if (!asked.has(`${id}/${branch}`) || (branch === 'main' && strongest(hows.get(id) ?? 'look', how) !== (hows.get(id) ?? 'look'))) throw new NeedMore([{ artifact: id, branch, how }])
        const found = at(id, branch)
        return found === undefined || found.role === undefined ? notThere() : found
      },
      openNew: async (id, branch) => {
        const row = await tx.one(artifact.one, { id }), opened = row === undefined ? undefined : await this.#sync(tx, asking.organisation, row, branch)
        if (opened === undefined) return notThere()
        asked.add(`${id}/${branch}`)
        files.set(`${id}/${branch}`, opened)
        if (branch === 'main') hows.set(id, 'save')
        return opened
      },
      version: (opened, revision) => this.#version(tx, opened.held.key, opened.type, revision),
      reach: (held, revision) => this.#reach(tx, held, revision),
      did: (held, change) => { held.done(change); keep.did({ key: held.key, change, held }) },
      later: keep.later,
    }
  }

  async #sync(tx: Transaction, organisation: string, row: Artifact, branch: string): Promise<Opened | undefined> {
    const key: FileKey = { organisation, artifact: row.id, branch }, name = nameOfFile(key), type = this.world.types.get(row.type)
    if (type === undefined) throw new Error(`This server does not know the type ${row.type}`)
    const draft = branch === 'main' ? undefined : await tx.one(draftFile.one, { draft: branch, artifact: row.id })
    if (branch !== 'main' && draft === undefined) return undefined
    const target = draft?.revision ?? row.revision
    let held = this.#open.get(name)
    if (held !== undefined && held.revision > target) { this.#open.delete(name); held = undefined }
    if (held === undefined) {
      held = await this.#load(tx, key, type, draft, row)
      this.#open.set(name, held)
    }
    const missed = await this.#changes(tx, key, held.revision, target)
    if (missed.length > 0) this.#open.delete(name)
    for (const change of missed) held.catchUp(change)
    if (missed.length > 0) this.#open.set(name, held)
    if (held.revision !== target) { this.#open.delete(name); throw new Error(`The history of ${row.id} has a gap`) }
    held.use(this.world.now().getTime())
    return { row, role: roleFrom(row.role), held, type, draft }
  }
  async #load(tx: Transaction, key: FileKey, type: Served, draft: DraftFile | undefined, row: Artifact): Promise<HeldFile> {
    const upTo = draft?.began_at ?? row.revision, main = await this.#version(tx, key, type, upTo)
    if (draft === undefined) return main
    return new HeldFile(key, main.file, 0)
  }
  async #version(tx: Transaction, key: FileKey, type: Served, revision: number): Promise<HeldFile> {
    const from = await tx.one(snapshot.before, { artifact: key.artifact, revision })
    if (from === undefined) throw new Error(`${key.artifact} has no saved file`)
    const held = new HeldFile(key, type.open(await this.world.files.get(key.organisation, from.path)), from.revision)
    for (const change of await this.#changes(tx, { ...key, branch: 'main' }, from.revision, revision)) held.catchUp(change)
    return held
  }
  async #changes(tx: Transaction, key: FileKey, after: number, to: number): Promise<readonly Change[]> {
    if (after >= to) return []
    const rows = await tx.all(changes.between, { artifact: key.artifact, branch: key.branch, after, to })
    const names = new Map((await tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [p.id, p.name]))
    return rows.map((row) => changeFrom(row, names))
  }
  async #reach(tx: Transaction, held: HeldFile, revision: number): Promise<void> {
    if (revision < held.oldest) held.remember(await this.#changes(tx, held.key, revision, held.oldest))
  }
}
class Again extends Error {}
