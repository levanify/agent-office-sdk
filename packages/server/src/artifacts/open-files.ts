import { refuse, type Refusal } from '@office/core'
import { nameOfFile, type FileKey, type HeldFile } from './held.ts'

interface Coming {
  readonly organisation: string
  readonly weight: number
}
export interface Admitted {
  readonly holds: (held: HeldFile) => void
  readonly leaves: () => void
}
export interface Needed {
  readonly server: number
  readonly workers: number | undefined
}
export interface Memory {
  readonly budget: number
  readonly ceiling: number
  readonly largest: number
  readonly server: number
  readonly neededFor: (weight: number) => Needed
  readonly now: () => number
  readonly used: () => number
  readonly pause: () => Promise<void>
  readonly others: () => Promise<void>
}
export class NeedsRoom extends Error {
  readonly weight: number
  readonly refusal: Refusal
  constructor(weight: number, refusal: Refusal) {
    super('The memory of the files that were let go is not free yet')
    this.weight = weight
    this.refusal = refusal
  }
}
export const worstPeak = 1.95
const margin = 1.25
export const whileOpening = worstPeak * margin
export const shareOfOneOrganisation = 3 / 4
const pauses = 100,
  patience = 60_000,
  forgotten = 5 * patience,
  gigabytes = (bytes: number): number => Math.ceil(bytes / 1024 ** 3 - 0.05)
const tooLarge = ({ server, workers }: Needed, there: number): Refusal =>
  refuse(
    'too_large',
    `This file is too large to be changed on this server, or to be shared or moved once it has been changed. ${
      server > there
        ? `That needs a server with about ${gigabytes(server)} GB of memory, and this one has ${gigabytes(there)} GB`
        : 'This server has enough memory for it'
    }${
      workers === undefined
        ? ''
        : `. The people who run the server also have to set OFFICE_WORKER_MEMORY to ${workers}, so that it can write the file`
    }. An agent can still read it, and people who may edit it can download it as it was uploaded. To show it to others, upload it into a workspace that is shared with them. To change it, split it into smaller files`,
  )
export const tooMany = (): Refusal =>
  refuse(
    'again',
    'Your organisation has too many large files open at the moment. Close some of them, or try again in a minute',
    60,
  )

const noRoom = (): Refusal =>
  refuse(
    'again',
    'This server has not enough free memory for this file at the moment. Try again in a minute. If this goes on, split the file into smaller ones, or give the server more memory',
    60,
  )

const tooBusy = (): Refusal =>
  refuse(
    'again',
    'This server is too busy for a file of this size, and that has not changed for more than a minute. It helps to close other large files and to wait some minutes. If this happens often, split the file into smaller ones, or give the server more memory',
    120,
  )
interface Waiting {
  readonly since: number
  readonly last: number
}

export class OpenFiles {
  readonly #open = new Map<string, HeldFile>()
  readonly #coming = new Map<Coming, HeldFile['file'] | undefined>()
  readonly #waiting = new Map<string, Waiting>()
  readonly #memory: Memory
  readonly #isShown: (name: string) => boolean
  constructor(memory: Memory, isShown: (name: string) => boolean) {
    this.#memory = memory
    this.#isShown = isShown
  }
  readonly others = (): Promise<void> => this.#memory.others()
  get size(): number {
    return this.#open.size
  }
  readonly get = (name: string): HeldFile | undefined => this.#open.get(name)
  readonly names = (): readonly string[] => [...this.#open.keys()]
  has(artifact: string, branch: string, openedBy?: string): boolean {
    for (const held of this.#open.values())
      if (held.key.artifact === artifact && held.key.branch === branch)
        if (openedBy === undefined || held.wasOpenedBy(openedBy)) return true
    return false
  }
  readonly keep = (held: HeldFile): void => {
    this.#open.set(nameOfFile(held.key), held)
  }
  readonly drop = (name: string): void => {
    this.#open.delete(name)
  }

  refusalFor({ weight, key: { organisation } }: HeldFile): Refusal | undefined {
    const share = this.#memory.budget * shareOfOneOrganisation
    if (weight > Math.min(share, this.#memory.largest)) return this.#tooLarge(weight)
    while ((this.#weights().get(organisation) ?? 0) > share) {
      const next = this.#oldest([organisation])
      if (next === undefined) return tooMany()
      this.#close(next)
    }
    return undefined
  }
  fit(): void {
    for (;;) {
      const weights = this.#weights()
      if ([...weights.values()].reduce((sum, its) => sum + its, 0) <= this.#memory.budget) return
      const next = this.#oldest(this.#byWeight(weights))
      if (next === undefined) return
      this.#close(next)
    }
  }
  letGo(olderThan: number): void {
    for (const [name, held] of this.#open) if (held.usedAt < olderThan && this.#isFree(name, held)) this.#close(name)
  }

  async room(weight: number): Promise<boolean> {
    for (let i = 0; i < pauses; i++) {
      if (this.#hasRoom(weight)) return true
      await this.#memory.pause()
    }
    if (this.#hasRoom(weight)) return true
    const next = this.#oldest(this.#byWeight(this.#weights()))
    if (next !== undefined) this.#close(next)
    return false
  }
  admit(key: FileKey, weight: number): Admitted | Refusal | NeedsRoom {
    const { organisation } = key,
      share = this.#memory.budget * shareOfOneOrganisation
    if (weight > Math.min(share, this.#memory.largest)) return this.#tooLarge(weight)
    for (;;) {
      const weights = this.#weights(),
        own = (weights.get(organisation) ?? 0) + weight,
        all = [...weights.values()].reduce((sum, its) => sum + its, weight)
      if (own <= share && all <= this.#memory.budget) break
      const next = this.#oldest(own > share ? [organisation] : this.#byWeight(new Map(weights).set(organisation, own)))
      if (next === undefined) {
        if (own <= this.#memory.budget - share) break
        return tooMany()
      }
      this.#close(next)
    }
    if (!this.#hasRoom(weight)) return new NeedsRoom(weight, this.#waitsFor(nameOfFile(key)))
    this.#waiting.delete(nameOfFile(key))
    const coming: Coming = { organisation, weight }
    this.#coming.set(coming, undefined)
    return {
      holds: (held) => {
        this.#coming.set(coming, held.file)
      },
      leaves: () => {
        this.#coming.delete(coming)
      },
    }
  }
  #tooLarge(weight: number): Refusal {
    return tooLarge(this.#memory.neededFor(weight), this.#memory.server)
  }
  #waitsFor(name: string): Refusal {
    const now = this.#memory.now()
    for (const [other, { last }] of this.#waiting) if (now - last > forgotten) this.#waiting.delete(other)
    const since = this.#waiting.get(name)?.since ?? now
    this.#waiting.set(name, { since, last: now })
    return now - since < patience ? noRoom() : tooBusy()
  }
  #isFree(name: string, held: HeldFile): boolean {
    return !held.isInUse && !this.#isShown(name)
  }
  #close(name: string): void {
    const held = this.#open.get(name)
    this.#open.delete(name)
    held?.file.close()
  }
  #hasRoom(weight: number): boolean {
    const used = this.#memory.used()
    return used + weight * worstPeak <= this.#memory.ceiling && used + weight * whileOpening <= this.#memory.server
  }
  #weights(): Map<string, number> {
    const weights = new Map<string, number>(),
      open = new Set([...this.#open.values()].map((held) => held.file)),
      add = (organisation: string, weight: number): void => {
        weights.set(organisation, (weights.get(organisation) ?? 0) + weight)
      }
    for (const held of this.#open.values()) add(held.key.organisation, held.weight)
    for (const [{ organisation, weight }, file] of this.#coming)
      if (file === undefined || !open.has(file)) add(organisation, weight)
    return weights
  }
  #byWeight(weights: ReadonlyMap<string, number>): readonly string[] {
    return [...weights].sort(([, a], [, b]) => b - a).map(([organisation]) => organisation)
  }
  #oldest(organisations: readonly string[]): string | undefined {
    for (const organisation of organisations) {
      const [first] = [...this.#open]
        .filter(([name, held]) => held.key.organisation === organisation && this.#isFree(name, held))
        .sort(([, a], [, b]) => a.usedAt - b.usedAt)
      if (first !== undefined) return first[0]
    }
    return undefined
  }
}
