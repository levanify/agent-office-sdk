import { Effect, Exit } from 'effect'

const throughAll =
  (concurrency: 1 | 'unbounded') =>
  <E>(works: Iterable<Effect.Effect<unknown, E>>): Effect.Effect<void, E> =>
    Effect.gen(function* () {
      const ends = yield* Effect.forEach(works, (work) => Effect.exit(work), { concurrency })
      for (const end of ends) if (Exit.isFailure(end)) yield* end
    })
export const toTheEnd = throughAll('unbounded')
export const oneAfterAnother = throughAll(1)
