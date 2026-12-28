import type { ErrorValue, Scalar } from '../model/cell.ts'
import { apart, compare, leftover, ties } from '../values/comparing.ts'
import type { Desk } from '../values/desk.ts'
import { weighed } from '../values/long-text.ts'
import { fitting } from '../values/text-length.ts'
import { raised } from '../values/powers.ts'
import { toNumber, toText } from '../values/reading.ts'
import { failures, isFailure } from '../values/value.ts'
import type { Operator } from './formula-tree.ts'

export type Work = (left: Scalar, right: Scalar) => Scalar
export interface Habits {
  readonly date1904: boolean
  readonly textIsZero: boolean
}

const maths = {
  '+': (a: number, b: number) => a + b,
  '-': (a: number, b: number) => a - b,
  '*': (a: number, b: number) => a * b,
  '/': (a: number, b: number) => (b === 0 ? failures.zero : a / b),
  '^': raised,
} as const
const orders = {
  '<': (d: number) => d < 0,
  '>': (d: number) => d > 0,
  '<=': (d: number) => d <= 0,
  '>=': (d: number) => d >= 0,
} as const
export const weighing = (by: Operator, work: Work, desk: Pick<Desk, 'spend'>): Work =>
  by === '&' ? (left, right) => weighed(desk, work(left, right)) : work
export function workFor(by: Operator, last: boolean, habits: Habits): Work {
  switch (by) {
    case '&':
      return (left, right) =>
        isFailure(left) ? left : isFailure(right) ? right : fitting(toText(left) + toText(right))
    case '+':
    case '-':
    case '*':
    case '/':
    case '^': {
      const work = maths[by],
        tidy = last && (by === '+' || by === '-')
      const read = (value: Scalar): number | ErrorValue =>
        typeof value === 'number'
          ? value
          : typeof value === 'string' && habits.textIsZero
            ? 0
            : toNumber(value, habits.date1904)
      return (left, right) => {
        const a = read(left)
        if (typeof a !== 'number') return a
        const b = read(right)
        if (typeof b !== 'number') return b
        const result = work(a, b)
        return typeof result !== 'number'
          ? result
          : !Number.isFinite(result)
            ? failures.number
            : tidy
              ? leftover(a, b, result)
              : result
      }
    }
    case '=':
    case '<>': {
      const wanted = by === '='
      return (left, right) =>
        typeof left === 'number' && typeof right === 'number'
          ? (apart(left, right) === 0) === wanted
          : isFailure(left)
            ? left
            : isFailure(right)
              ? right
              : ties(left, right) === wanted
    }
    case '<':
    case '>':
    case '<=':
    case '>=': {
      const fits = orders[by]
      return (left, right) =>
        typeof left === 'number' && typeof right === 'number'
          ? fits(apart(left, right))
          : isFailure(left)
            ? left
            : isFailure(right)
              ? right
              : fits(compare(left, right))
    }
  }
}
export const signWork =
  (habits: Habits, change: (n: number) => number): ((value: Scalar) => Scalar) =>
  (value) => {
    const n = toNumber(value, habits.date1904)
    return typeof n === 'number' ? change(n) : n
  }
