import type { Refusal } from '@office/core'
import { Deferred, Effect, Schema } from 'effect'

export class HostFailed extends Schema.TaggedError<HostFailed>()('HostFailed', { cause: Schema.Unknown }) {}
export type Asked<T> = Effect.Effect<T, HostFailed>
interface Batch {
  readonly sync: () => Promise<unknown>
}

export const asked = <T>(start: () => PromiseLike<T>): Asked<T> =>
  Effect.tryPromise({ try: () => start(), catch: (cause) => new HostFailed({ cause }) })
export const synced = (context: Batch): Asked<unknown> => asked(() => context.sync())
const guarded = <T>(work: Asked<T>): Asked<T> =>
  Effect.catchDefect(work, (cause) => Effect.fail(new HostFailed({ cause })))
export const answered = <T>(work: Asked<T>): Promise<T> =>
  Effect.runPromise(Effect.mapError(guarded(work), ({ cause }) => cause))
export const orRefused = <T>(work: Asked<T>, refusal: () => Refusal): Effect.Effect<T | Refusal> =>
  Effect.catchTag(guarded(work), 'HostFailed', () => Effect.sync(refusal))
export function atOnce<T, E>(work: Effect.Effect<T, E>): Effect.Effect<T, E> {
  let now: Deferred.Deferred<T, E> | undefined
  const forget = Effect.sync(() => {
    now = undefined
  })
  return Effect.suspend(() => {
    if (now !== undefined) return Deferred.await(now)
    const end = Deferred.makeUnsafe<T, E>()
    now = end
    Effect.runFork(Deferred.into(Effect.ensuring(work, forget), end))
    return Deferred.await(end)
  })
}
export const inHost = <Context, T>(
  host: { readonly run: <Answer>(perform: (context: Context) => Promise<Answer>) => Promise<Answer> },
  perform: (context: Context) => Asked<T>,
): Asked<T> => asked(() => host.run((context) => answered(perform(context))))
