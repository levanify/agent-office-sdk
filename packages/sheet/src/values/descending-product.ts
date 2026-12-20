import type { Desk } from './desk.ts'
import { failures } from './value.ts'

export function descendingProduct(desk: Desk, number: number, step: 1 | 2) {
  if (number < 1 - step) return failures.number
  let product = 1
  for (let factor = Math.trunc(number); factor > 1; factor -= step) {
    desk.spend(1)
    product *= factor
    if (!Number.isFinite(product)) return failures.number
  }
  return product
}
