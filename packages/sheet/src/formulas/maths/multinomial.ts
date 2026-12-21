import { defineFunction } from '../../values/define-function.ts'
import { eachInteger } from '../../values/integer-inputs.ts'
import { binomial } from '../../values/selections.ts'
import { failures } from '../../values/value.ts'

export const multinomial = defineFunction({
  name: 'MULTINOMIAL', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    let size = 0, count: number | typeof failures.number = 1
    const error = eachInteger(desk, inputs, (n) => {
      if (n === 0 || typeof count !== 'number') return
      const ways = binomial(desk, size, n)
      count = typeof ways === 'number' ? count * ways : ways
      size += n
    })
    return error ?? count
  },
})
