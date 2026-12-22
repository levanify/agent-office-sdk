import { isRefusal, type Change, type Refusal, type Role } from '@office/core'
import type { RightToChange } from '../access/right-to-change.ts'
import type { Artifact } from '../store/artifact.ts'
import type { DraftFile } from '../store/draft-file.ts'
import type { RestsOn } from '../store/sent.ts'
import { freshId, type Entered, type FileStore, type Transaction } from '../store/together/transaction.ts'
import type { HeldFile, FileKey } from './held.ts'
import type { Registry, Served } from './open-file.ts'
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
  readonly did: (held: HeldFile, change: Change) => void
  readonly later: (run: () => void) => void
}
export class NeedMore extends Error {
  readonly wanted: readonly Wanted[]
  constructor(wanted: readonly Wanted[]) {
    super('More files are needed')
    this.wanted = wanted
  }
}
export class NeedsWorker extends Error {
  readonly go: () => Promise<void>
  constructor(go: () => Promise<void>) {
    super('This is worked out apart from the open files')
    this.go = go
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

const joined = (wanted: readonly Wanted[]): readonly Wanted[] => {
  const all = new Map<string, Wanted>()
  for (const w of wanted)
    all.set(nameOf(w), {
      ...w,
      how: strongest(all.get(nameOf(w))?.how ?? 'look', w.how),
      agreedBy: w.agreedBy ?? all.get(nameOf(w))?.agreedBy,
    })
  return [...all.values()]
}

export class Again extends Error {}
type Results = { readonly [K in TaskName]: Map<string, Apart<K> | Refusal> }
export class WorkedOut {
  readonly newDraft = freshId('d')
  readonly #workshop: Workshop
  readonly #results: Results = {
    begin: new Map(),
    pdfFiles: new Map(),
    save: new Map(),
    send: new Map(),
    read: new Map(),
    compare: new Map(),
    entries: new Map(),
    links: new Map(),
    cites: new Map(),
    whoWrote: new Map(),
    marks: new Map(),
    write: new Map(),
    pdf: new Map(),
    picture: new Map(),
    view: new Map(),
    countPages: new Map(),
    cut: new Map(),
    comeBack: new Map(),
    calculate: new Map(),
    goBack: new Map(),
  }
  constructor(workshop: Workshop) {
    this.#workshop = workshop
  }
  done<K extends TaskName>(name: K, which: string): Apart<K> | Refusal | undefined {
    return this.#results[name].get(which)
  }
  async of<K extends TaskName>(
    name: K,
    which: string,
    gather: () => Promise<Gathered<K> | Refusal>,
    whose: readonly string[],
  ): Promise<Apart<K> | Refusal> {
    const results = this.#results[name],
      there = results.get(which)
    if (there !== undefined) return there
    const gathered = await gather()
    if (isRefusal(gathered)) return gathered
    const { takes, revision } = gathered
    throw new NeedsWorker(async () => {
      const made = await this.#workshop.run(name, takes, whose)
      results.set(which, isRefusal(made) ? made : { made, revision })
    })
  }
}
export async function finish<T>(
  workshop: Workshop,
  first: readonly Wanted[],
  turn: (wanted: readonly Wanted[], apart: WorkedOut) => Promise<T | Refusal | NeedMore | NeedsWorker | Again>,
): Promise<T | Refusal> {
  const apart = new WorkedOut(workshop)
  let wanted = joined(first),
    lost = 0
  for (;;) {
    const result = await turn(wanted, apart)
    if (result instanceof NeedMore) {
      const all = joined([...wanted, ...result.wanted])
      if (all.length === wanted.length && all.every((w, i) => w.how === wanted[i]?.how))
        throw new Error('A file was asked for again after it was opened', { cause: result })
      wanted = all
    } else if (result instanceof NeedsWorker) await result.go()
    else if (!(result instanceof Again)) return result
    else if (++lost > 40)
      throw new Error('This could not be finished, as too much else was going on', { cause: result })
  }
}
