import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function selections(desk: Desk, number: number, chosen: number, repetition: 'with' | 'without') {
  const n = Math.trunc(number), k = Math.trunc(chosen)
  if (repetition === 'with' && n === 0 && k === 0) return 1
  const remaining = repetition === 'with' ? n - 1 : n - k
  if (number < 0 || chosen < 0 || remaining < 0) return failures.number
  return binomial(desk, remaining, k)
}

export function binomial(desk: Desk, left: number, right: number) {
  const steps = Math.min(left, right), base = Math.max(left, right)
  if (steps === 0) return 1
  let count = 1
  for (let i = 1; i < steps; i++) {
    desk.spend(1)
    count *= (base + i) / (i + 1)
    if (!Number.isFinite(count)) return failures.number
  }
  return count * (base + steps)
}
