import { defineFunction } from '../../values/define-function.ts'
import { descendingProduct } from '../../values/descending-product.ts'

export const factdouble = defineFunction({
  name: 'FACTDOUBLE', takes: ['number'], errors: 'passed',
  calculate: (desk, number) => {
    const n = Math.trunc(number)
    return descendingProduct(desk, n, Math.ceil(n / 2), 2)
  },
})
