import { Deferred, Effect } from 'effect'
import { reporting, type Report } from '../db/trouble.ts'

export class Going<A, E> {
  readonly #all = new Map<string, Deferred.Deferred<A, E>>()

  join(name: string, work: Effect.Effect<A, E>): Effect.Effect<A, E> {
    return Effect.suspend(() => {
      const before = this.#all.get(name)
      if (before !== undefined) return Deferred.await(before)
      const mine = Deferred.makeUnsafe<A, E>()
      this.#all.set(name, mine)
      return work.pipe(
        Effect.onExit((exit) =>
          Effect.suspend(() => {
            this.#all.delete(name)
            return Deferred.done(mine, exit)
          }),
        ),
        Effect.uninterruptible,
      )
    })
  }
}
export const aside = (report: Report, work: Effect.Effect<unknown, unknown>): void => {
  Effect.runFork(reporting(report)(work))
}
