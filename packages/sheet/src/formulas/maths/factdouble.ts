import { defineFunction } from '../../values/define-function.ts'
import { descendingProduct } from '../../values/descending-product.ts'

export const factdouble = defineFunction({
  name: 'FACTDOUBLE', takes: ['number'], errors: 'passed',
  calculate: (desk, number) => descendingProduct(desk, number, 2),
})
