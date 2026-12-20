import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const permut = defineFunction({
  name: 'PERMUT', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => {
    const n = Math.trunc(number), k = Math.trunc(chosen)
    if (number < 0 || chosen < 0 || k > n) return failures.number
    let product = 1
    for (let left = k; left > 0; left--) {
      desk.spend(1)
      product *= n - (left - 1)
      if (!Number.isFinite(product)) return failures.number
    }
    return product
  },
})
