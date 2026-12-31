import { Effect } from 'effect'

export const isMissing = (error: unknown): boolean =>
  typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
export const ifThere = <T>(ask: () => Promise<T>): Effect.Effect<T | undefined> =>
  Effect.tryPromise({ try: ask, catch: (error) => error }).pipe(
    Effect.catchIf(isMissing, () => Effect.undefined),
    Effect.orDie,
  )
