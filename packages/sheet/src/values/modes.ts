import type { Desk } from './desk.ts'
import { eachNumber, eachValue } from './totals.ts'
import { Block, Range, failures, isFailure, type Value } from './value.ts'

export function mostFrequent(desk: Desk, inputs: readonly Value[], kind: 'single' | 'multiple' | 'legacy') {
  const counts = new Map<number, number>()
  let maximum = 0
  const count = (number: number): void => {
    const times = (counts.get(number) ?? 0) + 1
    counts.set(number, times)
    maximum = Math.max(maximum, times)
  }
  if (kind === 'legacy') {
    for (const input of inputs) {
      const single = input instanceof Range && input.single
      const problem = eachValue(desk, input, (value, inside) => {
        if (!inside && typeof value === 'string' && desk.legacyTextArguments) return failures.value
        if (typeof value === 'number') count(value)
        return isFailure(value) ? value : single && value === null ? failures.value : undefined
      })
      if (problem !== undefined) return problem
    }
  } else {
    const problem = eachNumber(desk, inputs, count)
    if (problem !== undefined) return problem
  }
  if (maximum < 2) return failures.missing
  const modes: number[] = []
  for (const [number, times] of counts) {
    if (times !== maximum) continue
    if (kind !== 'multiple') return number
    modes.push(number)
  }
  return new Block(modes.length, 1, modes)
}
