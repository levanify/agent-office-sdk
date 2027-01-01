import type { Refusal } from '@office/core'
import { Deferred, Effect, Schema } from 'effect'

export class HostFailed extends Schema.TaggedError<HostFailed, { readonly brand: unique symbol }>()('HostFailed', {
  cause: Schema.Unknown,
}) {}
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
  Effect.runPromise(Effect.catchTag(guarded(work), 'HostFailed', ({ cause }) => Effect.die(cause)))
export const orRefused = <T>(work: Asked<T>, refusal: () => Refusal): Effect.Effect<T | Refusal> =>
  Effect.catchTag(guarded(work), 'HostFailed', () => Effect.sync(refusal))
export function goingOn<T, E>(work: Effect.Effect<T, E>, end = Deferred.makeUnsafe<T, E>()): Effect.Effect<T, E> {
  Effect.runFork(Deferred.into(work, end))
  return Deferred.await(end)
}
export function atOnce<T, E>(work: Effect.Effect<T, E>): Effect.Effect<T, E> {
  let now: Deferred.Deferred<T, E> | undefined
  const forget = Effect.sync(() => {
    now = undefined
  })
  return Effect.suspend(() => {
    if (now !== undefined) return Deferred.await(now)
    now = Deferred.makeUnsafe<T, E>()
    return goingOn(Effect.ensuring(work, forget), now)
  })
}
export const inHost = <Context, T>(
  host: { readonly run: <Answer>(perform: (context: Context) => Promise<Answer>) => Promise<Answer> },
  perform: (context: Context) => Asked<T>,
): Asked<T> => asked(() => host.run((context) => answered(perform(context))))
