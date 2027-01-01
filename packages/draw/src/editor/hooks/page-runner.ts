import { Cause, Deferred, Effect, Exit } from 'effect'
import type { Lifetime, Stop } from './lifetime.ts'

export class NotDone extends Error {
  readonly _tag = 'NotDone'
  constructor({ message, ...why }: { readonly message: string; readonly cause?: unknown }) {
    super(message, why)
  }
}
export type Asked<T> = Effect.Effect<T, NotDone>
export const notDone = (message: string, cause?: unknown): Effect.Effect<never, NotDone> =>
  Effect.fail(new NotDone({ message, ...(cause === undefined ? {} : { cause }) }))
const refusedWith = (cause: unknown): NotDone =>
  new NotDone({ message: cause instanceof Error ? cause.message : 'Something went wrong', cause })
export const asked = <T>(start: () => PromiseLike<T>): Asked<T> =>
  Effect.tryPromise({ try: () => start(), catch: refusedWith })
export const guarded = <T>(work: Asked<T>): Asked<T> =>
  Effect.catchDefect(work, (defect) => Effect.fail(refusedWith(defect)))
export const answered = <T>(work: Asked<T>): Promise<T> =>
  Effect.runPromise(Effect.catchTag(work, 'NotDone', ({ cause, message }) => Effect.die(cause ?? new Error(message))))

export function begin(work: Effect.Effect<unknown>, life?: Lifetime): Stop {
  if (life?.open === false) return () => undefined
  const fiber = Effect.runFork(work),
    interrupt = (): void => {
      fiber.interruptUnsafe()
    },
    stop = life?.until(interrupt) ?? interrupt
  fiber.addObserver((exit) => {
    stop()
    if (Exit.isFailure(exit) && Cause.hasDies(exit.cause)) void Promise.reject(Cause.squash(exit.cause))
  })
  return stop
}

export const beginWith = <T>(
  work: Asked<T>,
  done: (value: T) => void,
  report: (problem: NotDone) => void,
  life?: Lifetime,
): Stop => begin(Effect.match(guarded(work), { onSuccess: done, onFailure: report }), life)

export const startedInto = <T, E>(end: Deferred.Deferred<T, E>, work: Effect.Effect<T, E>): Effect.Effect<T, E> => {
  Effect.runFork(Deferred.into(work, end))
  return Deferred.await(end)
}
export function onceUntilItFails<T, E>(work: Effect.Effect<T, E>): Effect.Effect<T, E> {
  let now: Effect.Effect<T, E> | undefined
  const forget = Effect.sync(() => {
    now = undefined
  })
  return Effect.suspend(() => {
    if (now !== undefined) return now
    const end = Deferred.makeUnsafe<T, E>()
    now = Deferred.await(end)
    return startedInto(
      end,
      Effect.onError(work, () => forget),
    )
  })
}

export class OneAtATime {
  readonly #life: Lifetime | undefined
  #now: object | undefined
  #stop: Stop | undefined
  constructor(life?: Lifetime) {
    this.#life = life
  }
  get running(): boolean {
    return this.#now !== undefined
  }
  start(work: Effect.Effect<unknown>): void {
    this.stop()
    const mine = {}
    this.#now = mine
    const stop = begin(
      Effect.ensuring(
        work,
        Effect.sync(() => {
          if (this.#now === mine) this.#now = undefined
        }),
      ),
      this.#life,
    )
    if (this.#now === mine) this.#stop = stop
    else stop()
  }
  stop(): void {
    const stop = this.#stop
    this.#now = undefined
    this.#stop = undefined
    stop?.()
  }
}
