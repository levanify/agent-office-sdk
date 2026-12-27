export type Steps<T> = Generator<undefined, T, undefined>
export type IsOver = () => boolean
export const neverOver: IsOver = () => false
export function atOnce<T>(steps: Steps<T>): T {
  for (;;) {
    const next = steps.next()
    if (next.done === true) return next.value
  }
}
export type Start = (steps: Steps<void>) => void
export function* startedLater<T>(make: (start: Start) => T): Steps<T> {
  const waiting: Steps<void>[] = [],
    made = make((steps) => void waiting.push(steps))
  for (const steps of waiting) yield* steps
  return made
}
export function* someAtOnce<T>(items: Iterable<T>, each: (item: T) => void, size = 2_000): Steps<void> {
  let left = size
  for (const item of items) {
    if (--left < 0) {
      left = size
      yield
    }
    each(item)
  }
}
