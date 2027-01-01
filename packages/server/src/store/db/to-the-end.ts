import { Effect, Exit } from 'effect'

const throughAll = <E>(
  concurrency: 1 | 'unbounded',
  works: Iterable<Effect.Effect<unknown, E>>,
): Effect.Effect<void, E> =>
  Effect.gen(function* () {
    const ends = yield* Effect.forEach(works, (work) => Effect.exit(work), { concurrency })
    for (const end of ends) if (Exit.isFailure(end)) yield* end
  })
export const toTheEnd = <E>(works: Iterable<Effect.Effect<unknown, E>>): Effect.Effect<void, E> =>
  throughAll('unbounded', works)
export const oneAfterAnother = <E>(works: Iterable<Effect.Effect<unknown, E>>): Effect.Effect<void, E> =>
  throughAll(1, works)
