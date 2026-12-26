import type { IsOver, Steps } from '@office/core'

const longestTurn = 40
export async function inTurns<T>(begin: (isOver: IsOver) => Steps<T>, others: () => Promise<void>): Promise<T> {
  let until = performance.now() + longestTurn
  const isOver = (): boolean => performance.now() >= until,
    steps = begin(isOver)
  for (;;) {
    const next = steps.next()
    if (next.done === true) return next.value
    if (!isOver()) continue
    await others()
    until = performance.now() + longestTurn
  }
}
