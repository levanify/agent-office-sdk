import type { Database, Taken } from '../store/together/transaction.ts'

export interface LaneOptions { readonly database: Database; readonly kinds: readonly string[]; readonly one: (taken: Taken) => Promise<void>; readonly report: (error: unknown) => void }
export class Lane {
  readonly #its: LaneOptions
  #running: Promise<number> | undefined
  #again = false
  #first: (() => Promise<void>) | undefined
  constructor(its: LaneOptions) { this.#its = its }

  run(first?: () => Promise<void>): Promise<number> {
    this.#first = first ?? this.#first
    this.#again = true
    this.#running ??= this.#drain().finally(() => { this.#running = undefined })
    return this.#running
  }
  async #drain(): Promise<number> {
    const { database, kinds } = this.#its
    let done = 0
    while (this.#again) {
      const first = this.#first
      this.#again = false
      this.#first = undefined
      await first?.()
      for (let taken = await database.nextJob(kinds); taken !== undefined; taken = await database.nextJob(kinds)) { await this.#one(taken); done++ }
    }
    return done
  }
  async #one(taken: Taken): Promise<void> {
    const { database, one, report } = this.#its
    try { await one(taken); await database.finish(taken) } catch (error) { report(error) }
  }
}
