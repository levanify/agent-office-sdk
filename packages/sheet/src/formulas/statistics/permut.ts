import { defineFunction } from '../../values/define-function.ts'
import { descendingProduct } from '../../values/descending-product.ts'
import { failures } from '../../values/value.ts'

export const permut = defineFunction({
  name: 'PERMUT', takes: ['number', 'number'], errors: 'passed',
  calculate: (desk, number, chosen) => {
    const n = Math.trunc(number), k = Math.trunc(chosen)
    return n <= 0 || k > n ? failures.number : descendingProduct(desk, n, k, 1)
  },
})
