import type { Change, Refusal, Role } from '@office/core'
import type { RightToChange } from '../access/right-to-change.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import type { DraftFile } from '../store/draft-file.ts'
import type { RestsOn } from '../store/sent.ts'
import type { Entered, FileStore, Transaction } from '../store/together/transaction.ts'
import type { HeldFile, FileKey } from './held.ts'
import type { Served } from './open-file.ts'
import type { Registry } from './registry.ts'
import type { Memory } from './open-files.ts'
import type { TaskName, Tasks, Workshop } from './workbench.ts'
export interface World {
  readonly types: Registry
  readonly files: FileStore
  readonly workshop: Workshop
  readonly server: string
  readonly leaseSeconds: number
  readonly now: () => Date
  readonly report: (error: unknown) => void
  readonly right: RightToChange
  readonly memory: Memory
}
export type How = 'save' | 'source' | 'look'
export interface Wanted {
  readonly artifact: string
  readonly branch: string
  readonly how: How
  readonly agreedBy?: string | undefined
}
export interface About {
  readonly row: Artifact
  readonly role: Role | undefined
  readonly type: Served
  readonly draft: DraftFile | undefined
}
export interface Agreed {
  readonly id: string
  readonly name: string
}
export interface Opened extends About {
  readonly held: HeldFile
  readonly agreed?: Agreed | undefined
}
export interface Gathered<K extends TaskName> {
  readonly takes: Tasks[K]['takes']
  readonly revision: number
}
export interface Apart<K extends TaskName> {
  readonly made: Tasks[K]['gives']
  readonly revision: number
}
export interface Asking {
  readonly organisation: string
  readonly who: Entered | undefined
}
export type Opener = <T>(run: (tx: Transaction, asking: Asking) => Promise<T>) => Promise<T>
export interface Saved {
  readonly key: FileKey
  readonly change: Change
  readonly held: HeldFile
}
export type IsOpen = (artifact: string, branch: string) => boolean
export interface Work {
  readonly tx: Transaction
  readonly asking: Asking
  readonly world: World
  readonly file: (id: string, branch?: string, how?: How) => Opened | Refusal
  readonly about: (id: string, branch?: string) => Promise<About | Refusal>
  readonly workedOut: <K extends TaskName>(name: K, which: string) => Apart<K> | Refusal | undefined
  readonly apart: <K extends TaskName>(
    name: K,
    which: string,
    gather: () => Promise<Gathered<K> | Refusal>,
  ) => Promise<Apart<K> | Refusal>
  readonly isOpen: IsOpen
  readonly opened: (id: string, branch?: string) => Opened | undefined
  readonly asked: (id: string, branch?: string) => boolean
  readonly needed: (wanted: readonly Wanted[]) => void
  readonly covered: readonly string[]
  readonly newDraft: string
  readonly openNew: (id: string, branch: string) => Promise<Opened | Refusal>
  readonly version: (opened: Opened, revision: number) => Promise<HeldFile>
  readonly reach: (held: HeldFile, revision: number) => Promise<void>
  readonly did: (held: HeldFile, change: Change, weight: number) => void
  readonly weigh: (id: string, snapshot: Uint8Array, revision: number) => void
  readonly later: (run: () => void) => void
}
export class NeedMore extends Error {
  readonly wanted: readonly Wanted[]
  constructor(wanted: readonly Wanted[]) {
    super('More files are needed')
    this.wanted = wanted
  }
}
export interface Shows {
  readonly says: string
  readonly items: readonly { readonly name: string; readonly detail: string }[]
}
export class NeedsPerson extends Error {
  readonly shows: Shows
  readonly based: string
  readonly rests: RestsOn
  constructor(shows: Shows, based: string, rests: RestsOn) {
    super('A person has to say yes first')
    this.shows = shows
    this.based = based
    this.rests = rests
  }
}
export class NeedsDraft extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) {
    super(refusal.message)
    this.refusal = refusal
  }
}
export class Stopped extends Error {
  readonly refusal: Refusal
  constructor(refusal: Refusal) {
    super(refusal.message)
    this.refusal = refusal
  }
}
export const strongest = (a: How, b: How): How =>
  a === 'save' || b === 'save' ? 'save' : a === 'source' || b === 'source' ? 'source' : 'look'
export const nameOf = ({ artifact: id, branch }: Pick<Wanted, 'artifact' | 'branch'>): string => `${id}/${branch}`

export const joined = (wanted: readonly Wanted[]): readonly Wanted[] => {
  const all = new Map<string, Wanted>()
  for (const w of wanted)
    all.set(nameOf(w), {
      ...w,
      how: strongest(all.get(nameOf(w))?.how ?? 'look', w.how),
      agreedBy: w.agreedBy ?? all.get(nameOf(w))?.agreedBy,
    })
  return [...all.values()]
}

export async function visible(open: Opener, wanted: readonly Wanted[]): Promise<readonly string[]> {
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
export class FileQueues {
  readonly #waiting = new Map<string, Promise<void>>()
  has(name: string): boolean {
    return this.#waiting.has(name)
  }
  async enter(names: readonly string[]): Promise<() => void> {
    const releases: (() => void)[] = []
    for (const name of names) {
      const before = this.#waiting.get(name)
      const mine = Promise.withResolvers<undefined>(),
        tail = mine.promise.then(() => undefined)
      this.#waiting.set(name, tail)
      releases.push(() => {
        if (this.#waiting.get(name) === tail) this.#waiting.delete(name)
        mine.resolve(undefined)
      })
      if (before !== undefined) await before
    }
    return () => {
      for (const release of releases) release()
    }
  }
}
