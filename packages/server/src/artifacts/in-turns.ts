import type { Steps } from '@office/core'

const longestTurn = 40
const others = (): Promise<void> =>
  new Promise((go) => {
    setImmediate(go)
  })
export async function inTurns<T>(steps: Steps<T>): Promise<T> {
  for (;;) {
    const until = performance.now() + longestTurn
    do {
      const next = steps.next()
      if (next.done === true) return next.value
    } while (performance.now() < until)
    await others()
  }
}
