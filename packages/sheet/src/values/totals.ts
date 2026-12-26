import { largest } from '../model/extremes.ts'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { eachPlace, judged, type Condition } from './placing.ts'
import { toNumber } from './reading.ts'
import { Block, Lambda, LeftOut, Range, Several, failures, isFailure, type Value } from './value.ts'

export function eachValue(
  desk: Desk,
  input: Value,
  take: (value: Scalar, inside: boolean) => ErrorValue | undefined,
): ErrorValue | undefined {
  if (typeof input !== 'object' || input === null) return take(input, false)
  if (input instanceof LeftOut) return take(0, false)
  if (input instanceof Lambda) return failures.calculation
  if (input instanceof Range || input instanceof Several) {
    let problem: ErrorValue | undefined
    for (const range of input instanceof Range ? [input] : input.ranges) {
      desk.visit(range, (value) => {
        problem = take(value, true)
        return problem === undefined
      })
      if (problem !== undefined) return problem
    }
    return undefined
  }
  if (!(input instanceof Block)) return take(input, false)
  for (const value of input.filled.values) {
    const problem = take(value, true)
    if (problem !== undefined) return problem
  }
  const { rows, columns, rest } = input.filled
  for (let left = rest === null ? 0 : input.rows * input.columns - rows * columns; left > 0; left--) {
    const problem = take(rest, true)
    if (problem !== undefined) return problem
  }
  return undefined
}
export function eachNumber(desk: Desk, inputs: readonly Value[], take: (n: number) => void): ErrorValue | undefined {
  for (const input of inputs) {
    if (input instanceof Range) {
      let wrong: ErrorValue | undefined
      desk.visit(input, (value) => {
        if (typeof value === 'number') take(value)
        else if (isFailure(value)) wrong = value
        return wrong === undefined
      })
      if (wrong !== undefined) return wrong
      continue
    }
    const problem = eachValue(desk, input, (value, inside) => {
      if (typeof value === 'number') {
        take(value)
        return undefined
      }
      if (isFailure(value)) return value
      if (inside) return undefined
      const n = toNumber(value, desk.date1904)
      if (typeof n !== 'number') return n
      take(n)
      return undefined
    })
    if (problem !== undefined) return problem
  }
  return undefined
}
export class ScaledSum {
  #total = 0
  #scale = 1

  add(value: number): void {
    const term = value / this.#scale
    const next = this.#total + term
    if (Number.isFinite(next)) this.#total = next
    else {
      this.#total = this.#total / 2 + term / 2
      this.#scale *= 2
    }
  }

  result(divisor = 1): number {
    return (this.#total / divisor) * this.#scale
  }
}

function plainTotal([input, ...others]: readonly Value[]): number | undefined {
  if (!(input instanceof Block) || others.length > 0 || input.filled.rest !== null) return undefined
  let total = 0
  for (const value of input.filled.values)
    if (typeof value === 'number') total += value
    else if (isFailure(value)) return undefined
  return Number.isFinite(total) ? total : undefined
}
export function numericTotal(desk: Desk, inputs: readonly Value[], operation: 'sum' | 'average'): number | ErrorValue {
  const plain = operation === 'sum' ? plainTotal(inputs) : undefined
  if (plain !== undefined) return plain
  const total = new ScaledSum()
  let count = 0
  const problem = eachNumber(desk, inputs, (value) => {
    total.add(value)
    count++
  })
  if (problem !== undefined) return problem
  if (operation === 'sum') return total.result()
  return count === 0 ? failures.zero : total.result(count)
}
export function eachWhere(
  desk: Desk,
  from: Range,
  conditions: readonly Condition[],
  take: (value: Scalar) => ErrorValue | undefined,
): ErrorValue | undefined {
  const asked = judged(desk, conditions)
  if ('error' in asked) return asked
  const index = desk.indexed(from)
  let problem: ErrorValue | undefined
  eachPlace(desk, asked, desk.extent(from), (down, right) => {
    problem = take(index === undefined ? desk.read(from, down, right) : index.at(from.start + down + right))
    return problem === undefined
  })
  return problem
}
export interface Sum {
  readonly sum: number
  readonly count: number
}
export function sumWhere(desk: Desk, from: Range, conditions: readonly Condition[]): Sum | ErrorValue {
  let sum = 0,
    count = 0
  const problem = eachWhere(desk, from, conditions, (value) => {
    if (isFailure(value)) return value
    if (typeof value === 'number') {
      sum += value
      count++
    }
    return undefined
  })
  return problem ?? { sum, count }
}
export function countWhere(desk: Desk, conditions: readonly Condition[]): number | ErrorValue {
  const asked = judged(desk, conditions)
  if ('error' in asked) return asked
  const [{ range, judge }] = asked,
    { rows, columns } = range,
    index = asked.length === 1 ? desk.indexed(range) : undefined
  if (index !== undefined) return index.count(index.choose(judge), range.start, range.start + rows * columns - 1)
  let count = 0,
    seen = 0
  if (asked.length === 1) {
    desk.visit(range, (value) => {
      seen++
      if (judge.fits(value)) count++
      return undefined
    })
    return judge.fits(null) ? count + rows * columns - seen : count
  }
  const reaches = conditions.map((c) => desk.extent(c.range)),
    reach = {
      rows: largest(
        reaches.map((r) => r.rows),
        0,
      ),
      columns: largest(
        reaches.map((r) => r.columns),
        0,
      ),
    }
  eachPlace(desk, asked, reach, () => {
    count++
    return true
  })
  return asked.every((a) => a.judge.fits(null)) ? count + rows * columns - reach.rows * reach.columns : count
}
