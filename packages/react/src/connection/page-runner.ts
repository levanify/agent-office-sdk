import { Effect } from 'effect'
import { failureFrom, type Failure } from './failure.ts'

export type Work<T = void> = Effect.Effect<T, Failure>

export const promised = <T>(work: Work<T>): Promise<T> => Effect.runPromise(work)

export const fromPromise = <T>(start: () => PromiseLike<T>): Work<T> =>
  Effect.tryPromise({ try: () => start(), catch: failureFrom })

export const followedBy = <T>(work: Work<T>, after: Effect.Effect<void>): Work<T> =>
  Effect.flatMap(Effect.result(work), (end) => Effect.andThen(after, Effect.fromResult(end)))

export const settled = <T>(work: Work<T>): Work<T> =>
  Effect.catchDefect(work, (defect) => Effect.fail(failureFrom(defect)))
