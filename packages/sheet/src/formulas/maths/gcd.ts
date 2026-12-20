import { defineFunction } from '../../values/define-function.ts'
import { divisor, eachInteger } from '../../values/integer-inputs.ts'
import { failures } from '../../values/value.ts'

export const gcd = defineFunction({
  name: 'GCD', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => {
    let result: number | typeof failures.number = 0
    const error = eachInteger(desk, inputs, (n) => {
      if (!Number.isSafeInteger(n)) result = failures.number
      else if (typeof result === 'number') result = divisor(result, n)
    })
    return error ?? result
  },
})
