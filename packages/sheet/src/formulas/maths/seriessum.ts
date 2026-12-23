import { spelledOut } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { raised } from '../../values/powers.ts'
import { failures, isFailure } from '../../values/value.ts'

export const seriessum = defineFunction({
  name: 'SERIESSUM',
  takes: ['number', 'number', 'number', 'array'],
  errors: 'passed',
  calculate: (desk, x, n, m, coefficients) => {
    const { values } = spelledOut(desk, coefficients).filled
    if (values.length !== coefficients.rows * coefficients.columns) return failures.value
    desk.spend(values.length)
    let sum = 0
    for (const [index, coefficient] of values.entries()) {
      if (typeof coefficient !== 'number') return isFailure(coefficient) ? coefficient : failures.value
      const power = raised(x, n + index * m)
      if (typeof power !== 'number') return failures.number
      sum += coefficient * power
    }
    return sum
  },
})
