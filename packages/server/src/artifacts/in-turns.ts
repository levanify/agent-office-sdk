import { Effect } from 'effect'
import type { IsOver, Steps } from '@office/core'

const longestTurn = 40
export const inTurns = Effect.fn('inTurns')(function* <T>(
  begin: (isOver: IsOver) => Steps<T>,
  others: () => Effect.Effect<void>,
): Effect.fn.Return<T> {
  let until = performance.now() + longestTurn
  const isOver = (): boolean => performance.now() >= until,
    steps = begin(isOver)
  for (;;) {
    const next = steps.next()
    if (next.done === true) return next.value
    if (!isOver()) continue
    yield* others()
    until = performance.now() + longestTurn
  }
})
