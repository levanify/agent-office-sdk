import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const permutationa = defineFunction({
  name: 'PERMUTATIONA', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => {
    const n = Math.trunc(number), k = Math.trunc(chosen)
    if (number < 0 || k < 0) return failures.number
    if (n === 1 || k === 0) return 1
    let product = 1, factor = n
    for (let left = k; left > 0; left = Math.floor(left / 2)) {
      desk.spend(1)
      if (left % 2 === 1) product *= factor
      factor *= factor
    }
    return product
  },
})
