import { power } from '@office/core'
import type { ErrorValue } from '../model/cell.ts'
import { failures } from './value.ts'

const nearlyWhole = 1e-12
export function raised(a: number, b: number): number | ErrorValue {
  if (a === 0 && b === 0) return failures.number
  if (a === 0 && b < 0) return failures.zero
  if (a < 0 && !Number.isInteger(b)) {
    const root = Math.round(1 / b)
    if (root % 2 !== 0 && Math.abs(1 / b - root) < nearlyWhole) return -power(-a, b)
  }
  const result = power(a, b)
  return Number.isFinite(result) ? result : failures.number
}
