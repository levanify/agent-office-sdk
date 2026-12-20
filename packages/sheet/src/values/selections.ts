import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function selections(desk: Desk, number: number, chosen: number, repetition: 'with' | 'without') {
  const n = BigInt(Math.trunc(number)), k = BigInt(Math.trunc(chosen))
  if (n < k || k < 0n) return failures.number
  if (k === 0n) return 1
  const remaining = repetition === 'with' ? n - 1n : n - k
  const steps = remaining < k ? remaining : k, base = remaining + k - steps
  let count = 1n
  for (let i = 1n; i <= steps; i++) {
    desk.spend(1)
    count = count * (base + i) / i
    if (!Number.isFinite(Number(count))) return failures.number
  }
  return Number(count)
}
