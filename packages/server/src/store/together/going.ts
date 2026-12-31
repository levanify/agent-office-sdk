import { Deferred, Effect } from 'effect'
import { reporting, type Report } from '../db/trouble.ts'

export { toTheEnd } from '../db/to-the-end.ts'
export class Going<A, E> {
  readonly #all = new Map<string, Deferred.Deferred<A, E>>()

  readonly join = (name: string, work: Effect.Effect<A, E>): Effect.Effect<A, E> =>
    Effect.suspend(() => {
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
export const aside = (report: Report, work: Effect.Effect<unknown, unknown>): void => {
  Effect.runFork(reporting(report)(work))
}
export const asPromise =
  <Asked extends readonly unknown[], A, E>(work: (...asked: Asked) => Effect.Effect<A, E>) =>
  (...asked: Asked): Promise<A> =>
    Effect.runPromise(work(...asked))
