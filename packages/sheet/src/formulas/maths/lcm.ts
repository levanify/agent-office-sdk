import { defineFunction } from '../../values/define-function.ts'
import { divisor, eachInteger } from '../../values/integer-inputs.ts'
import { failures } from '../../values/value.ts'

export const lcm = defineFunction({
  name: 'LCM', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    let result = 1
    const error = eachInteger(desk, inputs, (n) => {
      if (n === 0) result = 0
      else if (result > 0 && Number.isSafeInteger(result)) result = result / divisor(result, n) * n
    })
    return error ?? (Number.isSafeInteger(result) ? result : failures.number)
  },
})
