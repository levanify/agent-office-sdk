import { Deferred, Effect } from 'effect'
import type { Trouble } from './trouble.ts'
import type { How, NeedMore, Stopped, Wanted } from './signals.ts'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { Change, Refusal, Role } from '@office/core'
import type { RightToChange } from '../access/right-to-change.ts'
import { artifact, type Artifact } from '../store/artifact.ts'
import type { DraftFile } from '../store/draft-file.ts'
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
export type Opener = <T, E>(
  run: (tx: Transaction, asking: Asking) => Effect.Effect<T, E>,
) => Effect.Effect<T, E | DatabaseTrouble>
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
  readonly file: (id: string, branch?: string, how?: How) => Effect.Effect<Opened | Refusal, NeedMore>
  readonly about: (id: string, branch?: string) => Effect.Effect<About | Refusal, Trouble>
  readonly workedOut: <K extends TaskName>(name: K, which: string) => Apart<K> | Refusal | undefined
  readonly apart: <K extends TaskName>(
    name: K,
    which: string,
    gather: () => Effect.Effect<Gathered<K> | Refusal, Trouble>,
  ) => Effect.Effect<Apart<K> | Refusal, Trouble>
  readonly isOpen: IsOpen
  readonly there: (id: string, branch?: string) => Opened | Refusal | undefined
  readonly opened: (id: string, branch?: string) => Effect.Effect<Opened | undefined, Stopped>
  readonly asked: (id: string, branch?: string) => boolean
  readonly needed: (wanted: readonly Wanted[]) => Effect.Effect<void, NeedMore>
  readonly covered: readonly string[]
  readonly newDraft: string
  readonly openNew: (id: string, branch: string) => Effect.Effect<Opened | Refusal, Trouble>
  readonly version: (opened: Opened, revision: number) => Effect.Effect<HeldFile, Trouble>
  readonly reach: (held: HeldFile, revision: number) => Effect.Effect<void, Trouble>
  readonly did: (held: HeldFile, change: Change, weight: number) => void
  readonly weigh: (id: string, snapshot: Uint8Array, revision: number) => void
  readonly later: (run: () => void) => void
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

export const visible = Effect.fn('visible')(function* (
  open: Opener,
  wanted: readonly Wanted[],
): Effect.fn.Return<readonly string[], DatabaseTrouble> {
  const roles = new Map<string, number | null>()
  const isSystem = yield* open((tx, { who }) =>
    Effect.gen(function* () {
      for (const { artifact: id } of wanted) roles.set(id, (yield* tx.one(artifact.one, { id }))?.role ?? null)
      return who === undefined
    }),
  )
  return [
    ...new Set(
      wanted.filter((w) => isSystem || w.agreedBy !== undefined || roles.get(w.artifact) !== null).map(nameOf),
    ),
  ].sort()
})
export class FileQueues {
  readonly #waiting = new Map<string, Deferred.Deferred<void>>()
  has(name: string): boolean {
    return this.#waiting.has(name)
  }
  inTurn<T, E>(names: readonly string[], work: Effect.Effect<T, E>): Effect.Effect<T, E> {
    return Effect.acquireUseRelease(
      Effect.forEach(names, (name) => this.#enter(name), { concurrency: 1 }),
      () => work,
      (all) => Effect.forEach(all, (leave) => leave, { concurrency: 1, discard: true }),
    )
  }
  #enter(name: string): Effect.Effect<Effect.Effect<void>> {
    return Effect.flatMap(Deferred.make<void>(), (mine) => {
      const leave = Effect.suspend(() => {
        if (this.#waiting.get(name) === mine) this.#waiting.delete(name)
        return Effect.asVoid(Deferred.succeed(mine, undefined))
      })
      const before = this.#waiting.get(name)
      this.#waiting.set(name, mine)
      return before === undefined ? Effect.succeed(leave) : Effect.as(Deferred.await(before), leave)
    })
  }
}
