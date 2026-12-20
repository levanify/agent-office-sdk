import type { Desk } from './desk.ts'
import { eachNumber } from './totals.ts'
import { failures, type Value } from './value.ts'

export function eachInteger(desk: Desk, inputs: readonly Value[], take: (integer: number) => void) {
  let negative: typeof failures.number | undefined
  const problem = eachNumber(desk, inputs, (value) => {
    if (value < 0) negative = failures.number
    else take(Math.trunc(value))
  })
  return problem ?? negative
}

export function divisor(a: number, b: number): number {
  while (b > 0) {
    const remainder = a % b
    a = b
    b = remainder
  }
  return a
}
