import { exponent, logarithm } from '@office/core'
import { compensatedSum } from '../../values/compensated-sum.ts'
import { databaseNumbers } from '../../values/database.ts'
import { defineFunction } from '../../values/define-function.ts'

export const dproduct = defineFunction({
  name: 'DPRODUCT', takes: ['array', 'value', 'array'], errors: 'swallowed',
  calculate: (desk, table, field, criteria) => {
    const numbers = databaseNumbers(desk, table, field, criteria)
    if ('error' in numbers) return numbers
    if (numbers.length === 0 || numbers.includes(0)) return 0
    let product = 1, sign = 1, scaled = false
    for (const value of numbers) {
      if (value < 0) sign = -sign
      product *= value
      if (!Number.isFinite(product) || Math.abs(product) < 2.2250738585072014e-308) scaled = true
    }
    return scaled ? sign * exponent(compensatedSum(numbers, (value) => logarithm(Math.abs(value)))) : product
  },
})
