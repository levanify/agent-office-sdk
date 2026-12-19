import { seededNumbers } from '@office/draw'

const none: readonly number[] = []
export class Turns {
  readonly seed: number
  readonly #source: () => number
  readonly #told: { readonly drawn: ReadonlyMap<number, readonly number[]>; readonly only: ReadonlySet<number> } | undefined
  readonly #drawn = new Map<number, number[]>()
  readonly #said: string[] = []
  readonly #at = { step: -1, read: 0 }
  constructor(seed: number, source: () => number = seededNumbers(seed), told?: { readonly drawn: ReadonlyMap<number, readonly number[]>; readonly only: readonly number[] }) {
    this.seed = seed
    this.#source = source
    this.#told = told === undefined ? undefined : { drawn: told.drawn, only: new Set(told.only) }
  }
  get drawn(): ReadonlyMap<number, readonly number[]> { return this.#drawn }
  get taken(): readonly number[] { return [...this.#drawn.keys()].filter((step) => step >= 0) }
  get said(): readonly string[] { return this.#said }
  *steps(length: number): Generator<number> {
    for (let step = 0; step < length; step++) {
      if (this.#told?.only.has(step) === false) continue
      this.#at.step = step
      this.#at.read = 0
      this.#drawn.set(step, [])
      yield step
    }
  }
  readonly say = (text: string): void => { this.#said.push(text) }
  readonly next = (): number => {
    const { step, read } = this.#at, number = (this.#told?.drawn.get(step) ?? none)[read] ?? this.#source(), here = this.#drawn.get(step)
    this.#at.read++
    if (here === undefined) this.#drawn.set(step, [number]); else here.push(number)
    return number
  }
}
export const turnsFrom = (from: Turns | number): Turns => (typeof from === 'number' ? new Turns(from) : from)
