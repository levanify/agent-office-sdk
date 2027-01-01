import type { Refusal } from '@office/core'
import { Effect, Result } from 'effect'

export const answersFor =
  (whyNot: (error: unknown) => Refusal | undefined) =>
  <T, E>(work: Effect.Effect<T, E>): Effect.Effect<T | Refusal, E> =>
    Effect.catchFilter(
      work,
      (error: E) => {
        const no = whyNot(error)
        return no === undefined ? Result.fail(error) : Result.succeed(no)
      },
      (no) => Effect.succeed(no),
    )
