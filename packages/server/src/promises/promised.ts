import { Effect } from 'effect'
import { asItCame } from '../store/db/trouble.ts'

export const promised =
  <Given extends readonly unknown[], T, E>(ask: (...given: Given) => Effect.Effect<T, E>) =>
  (...given: Given): Promise<T> =>
    Effect.runPromise(asItCame(ask(...given)))
