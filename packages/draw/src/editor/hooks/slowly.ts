import type { Lifetime, Stop } from './lifetime.ts'

export type Slow<Result> = Generator<undefined, Result>
const ofOnePicture = 10
export function slowly<Result>(lifetime: Lifetime, work: Slow<Result>, done: (result: Result) => void, milliseconds = 5): Stop {
  let stop: Stop = () => undefined
  const go = (pictureBegan: number): void => {
    const end = Math.min(performance.now() + milliseconds, pictureBegan + ofOnePicture)
    for (;;) {
      const step = work.next()
      if (step.done === true) { done(step.value); return }
      if (performance.now() >= end) break
    }
    stop = lifetime.frame(go)
  }
  stop = lifetime.frame(go)
  return () => { stop() }
}
export function atOnce<Result>(work: Slow<Result>): Result {
  for (;;) { const step = work.next(); if (step.done === true) return step.value }
}
