import { defineFunction } from '../../values/define-function.ts'
import { descendingProduct } from '../../values/descending-product.ts'
import { failures } from '../../values/value.ts'

export const permutationa = defineFunction({
  name: 'PERMUTATIONA', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => {
    const n = Math.trunc(number), k = Math.trunc(chosen)
    return n === 0 && k > 0 ? failures.number : descendingProduct(desk, n, k, 0)
  },
})
