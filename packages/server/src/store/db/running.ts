import { Effect } from 'effect'
import { asItCame, reporting, type Report } from './trouble.ts'

export const promised =
  <Given extends readonly unknown[], T, E>(ask: (...given: Given) => Effect.Effect<T, E>) =>
  (...given: Given): Promise<T> =>
    Effect.runPromise(asItCame(ask(...given)))
export const atOnce = <T, E>(work: Effect.Effect<T, E>): T => Effect.runSync(work)
export const begun = (work: Effect.Effect<unknown>): (() => void) => {
  const fiber = Effect.runFork(work)
  return () => {
    fiber.interruptUnsafe()
  }
}
export const aside = <E>(report: Report, work: Effect.Effect<unknown, E>): void => {
  begun(reporting(report)(work))
}
export const answerOf = <T>(ask: (signal: AbortSignal) => PromiseLike<T>): Effect.Effect<T> => Effect.promise(ask)
