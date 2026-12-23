import { refuse, type Refusal } from '@office/core'
import { nameOfFile, type HeldFile } from './held.ts'

interface Coming {
  readonly organisation: string
  readonly weight: number
}
export interface Admitted {
  readonly holds: (held: HeldFile) => void
  readonly leaves: () => void
}
export interface Memory {
  readonly budget: number
  readonly ceiling: number
  readonly largest: number
  readonly used: () => number
  readonly pause: () => Promise<void>
}
export class NeedsRoom extends Error {
  readonly weight: number
  constructor(weight: number) {
    super('The memory of the files that were let go is not free yet')
    this.weight = weight
  }
}
export const whileOpening = 1.75
const shareOfOneOrganisation = 3 / 4,
  pauses = 100
const tooLarge = (): Refusal =>
  refuse(
    'too_large',
    'This file is too large to be changed on this server. You can still read and download it. To change it, split it into smaller files, or give the server more memory',
  )
export const tooMany = (): Refusal =>
  refuse(
    'again',
    'Your organisation has too many large files open at the moment. Close some of them, or try again in a minute',
    60,
  )

export const noRoom = (): Refusal =>
  refuse(
    'again',
    'This server has not enough free memory for this file at the moment. Try again in a minute. If this goes on, split the file into smaller ones, or give the server more memory',
    60,
  )

export class OpenFiles {
  readonly #open = new Map<string, HeldFile>()
  readonly #coming = new Map<Coming, HeldFile['file'] | undefined>()
  readonly #memory: Memory
  readonly #isShown: (name: string) => boolean
  constructor(memory: Memory, isShown: (name: string) => boolean) {
    this.#memory = memory
    this.#isShown = isShown
  }
  get size(): number {
    return this.#open.size
  }
  readonly get = (name: string): HeldFile | undefined => this.#open.get(name)
  readonly names = (): readonly string[] => [...this.#open.keys()]
  readonly all = (): readonly HeldFile[] => [...this.#open.values()]
  readonly keep = (held: HeldFile): void => {
    this.#open.set(nameOfFile(held.key), held)
  }
  readonly drop = (name: string): void => {
    this.#open.delete(name)
  }

  refusalFor({ weight, key: { organisation } }: HeldFile): Refusal | undefined {
    const share = this.#memory.budget * shareOfOneOrganisation
    if (weight > Math.min(share, this.#memory.largest)) return tooLarge()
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
  admit(organisation: string, weight: number): Admitted | Refusal | NeedsRoom {
    const share = this.#memory.budget * shareOfOneOrganisation
    if (weight > Math.min(share, this.#memory.largest)) return tooLarge()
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
    if (!this.#hasRoom(weight)) return new NeedsRoom(weight)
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
  #isFree(name: string, held: HeldFile): boolean {
    return !held.isInUse && !this.#isShown(name)
  }
  #close(name: string): void {
    const held = this.#open.get(name)
    this.#open.delete(name)
    held?.file.close()
  }
  #hasRoom(weight: number): boolean {
    return this.#memory.used() + weight * whileOpening <= this.#memory.ceiling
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
