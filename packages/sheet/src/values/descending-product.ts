import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function descendingProduct(desk: Desk, start: number, count: number, step: 0 | 1 | 2) {
  if (start < 0 || count < 0) return failures.number
  if (start === 1 || count === 0) return 1
  let factor = BigInt(start), product = 1n
  for (let i = 0; i < count; i++) {
    desk.spend(1)
    product *= factor
    if (!Number.isFinite(Number(product))) return failures.number
    factor -= BigInt(step)
  }
  return Number(product)
}
