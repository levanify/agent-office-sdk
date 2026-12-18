interface Spent { readonly count: number; readonly until: number }
const minute = 60_000

export class Pace {
  readonly #spent = new Map<string, Spent>()
  readonly #now: () => Date
  constructor(now: () => Date) { this.#now = now }
  isWithin(whose: string, mostInAMinute: number): boolean {
    const now = this.#now().getTime(), before = this.#spent.get(whose), its = before === undefined || before.until <= now ? { count: 0, until: now + minute } : before
    if (this.#spent.size > 20_000) for (const [name, { until }] of this.#spent) if (until <= now) this.#spent.delete(name)
    this.#spent.set(whose, { ...its, count: its.count + 1 })
    return its.count < mostInAMinute
  }
}
