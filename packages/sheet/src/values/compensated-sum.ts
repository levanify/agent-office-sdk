import type { Numbers } from './samples.ts'

export function compensatedSum(numbers: Numbers, term: (value: number) => number) {
  let total = 0, correction = 0
  for (const value of numbers) {
    const add = term(value), next = total + add
    correction += Math.abs(total) >= Math.abs(add) ? (total - next) + add : (add - next) + total
    total = next
  }
  return total + correction
}
