import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { chiSquareAt } from './gamma-probability.ts'
import { eachPair, firstFailure } from './samples.ts'
import { type Block, failures } from './value.ts'

export function observedCounts(desk: Desk, actual: Block, expected: Block) {
  const { rows, columns } = actual
  if (rows !== expected.rows || columns !== expected.columns || rows * columns < 2) return firstFailure(actual, expected) ?? failures.missing
  let statistic = 0, count = 0, invalid: ErrorValue | undefined
  const problem = eachPair(desk, actual, expected, (observed, target) => {
    if (target <= 0) {
      invalid ??= target === 0 ? failures.zero : failures.number
      return
    }
    const difference = observed - target
    statistic += difference * (difference / target)
    count++
  })
  if (problem !== undefined) return problem
  if (invalid !== undefined) return invalid
  if (count === 0) return failures.missing
  const degrees = Math.max(1, rows - 1) * Math.max(1, columns - 1)
  return chiSquareAt(desk, statistic, degrees, 'right')
}
