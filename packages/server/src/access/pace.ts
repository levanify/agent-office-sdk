import { limits } from './limits.data.ts'

const minute = 60_000
export type Asks = keyof typeof limits.inAMinute
export class Pace {
  readonly #now: () => Date
  #spent = new Map<string, number>()
  #minute = 0
  constructor(now: () => Date) { this.#now = now }
  isWithin(what: Asks, whose: string, count = 1, most: number = limits.inAMinute[what]): boolean {
    const now = Math.floor(this.#now().getTime() / minute), name = `${what} ${whose}`
    if (now !== this.#minute) { this.#minute = now; this.#spent = new Map() }
    const spent = (this.#spent.get(name) ?? 0) + count
    this.#spent.set(name, spent)
    return spent <= most
  }
  owes(key: string): void { this.isWithin('key', `${key} of somebody`, 1, Infinity) }
  withWhatWasOwed(key: string): number {
    const name = `key ${key} of somebody`, owed = this.#spent.get(name) ?? 0
    this.#spent.delete(name)
    return owed + 1
  }
}
