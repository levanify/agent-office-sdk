import { defineFunction } from '../../values/define-function.ts'
import { descendingProduct } from '../../values/descending-product.ts'

export const fact = defineFunction({
  name: 'FACT', takes: ['number'], errors: 'passed',
  calculate: (desk, number) => {
    const n = Math.trunc(number)
    return descendingProduct(desk, n, n, 1)
  },
})
