import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { reporting } from '../store/db/trouble.ts'
import { Going } from '../store/together/going.ts'
import type { Database, Taken } from '../store/together/transaction.ts'

export interface LaneOptions<E> {
  readonly database: Database
  readonly kinds: readonly string[]
  readonly one: (taken: Taken) => Effect.Effect<void, E>
  readonly report: (error: unknown) => void
}
export class Lane<E> {
  readonly #its: LaneOptions<E>
  readonly #running = new Going<number, Trouble>()
  #again = false
  #first: (() => Effect.Effect<void, Trouble>) | undefined
  constructor(its: LaneOptions<E>) {
    this.#its = its
  }

  run(first?: () => Effect.Effect<void, Trouble>): Effect.Effect<number, Trouble> {
    return Effect.suspend(() => {
      this.#first = first ?? this.#first
      this.#again = true
      return this.#running.join('all', this.#drain())
    })
  }
  #drain(): Effect.Effect<number, Trouble> {
    return Effect.gen({ self: this }, function* () {
      const { database, kinds } = this.#its
      let done = 0
      while (this.#again) {
        const first = this.#first
        this.#again = false
        this.#first = undefined
        if (first !== undefined) yield* first()
        for (let taken = yield* database.nextJob(kinds); taken !== undefined; taken = yield* database.nextJob(kinds)) {
          yield* this.#one(taken)
          done++
        }
      }
      return done
    })
  }
  #one(taken: Taken): Effect.Effect<void, Trouble> {
    const { database, one, report } = this.#its
    return Effect.asVoid(reporting(report)(Effect.andThen(one(taken), database.finish(taken))))
  }
}
