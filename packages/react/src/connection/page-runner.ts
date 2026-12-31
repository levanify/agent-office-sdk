import { Cause, Deferred, Effect, Exit, Fiber } from 'effect'
import type { Lifetime, Stop } from '@office/draw/editor'
import { failureFrom, type Failure } from './failure.ts'

export type Work<T = void> = Effect.Effect<T, Failure>

export const promised = <T>(work: Work<T>): Promise<T> => Effect.runPromise(work)

export const fromPromise = <T>(start: () => PromiseLike<T>): Work<T> =>
  Effect.tryPromise({ try: () => start(), catch: failureFrom })

export const followedBy = <T>(work: Work<T>, after: Work): Work<T> =>
  Effect.matchEffect(work, {
    onFailure: (failure) => Effect.andThen(after, Effect.fail(failure)),
    onSuccess: (value) => Effect.as(after, value),
  })

export const settled = <T>(work: Work<T>): Work<T> =>
  Effect.catchDefect(work, (defect) => Effect.fail(failureFrom(defect)))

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

export const started = <T, E>(work: Effect.Effect<T, E>): Effect.Effect<T, E> => Fiber.join(Effect.runFork(work))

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
