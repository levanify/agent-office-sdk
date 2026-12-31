import { Effect, Exit } from 'effect'

export const toTheEnd = <E>(works: Iterable<Effect.Effect<unknown, E>>): Effect.Effect<void, E> =>
  Effect.gen(function* () {
    const ends = yield* Effect.forEach(works, (work) => Effect.exit(work), { concurrency: 'unbounded' })
    for (const end of ends) if (Exit.isFailure(end)) yield* end
  })
