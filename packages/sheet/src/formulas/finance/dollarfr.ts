import { defineFunction } from '../../values/define-function.ts'
import { fractionalPrice } from '../../values/fractional-price.ts'

export const dollarfr = defineFunction({
  name: 'DOLLARFR', takes: ['strict', 'strict'], errors: 'passed',
  calculate: (_, price, fraction) => fractionalPrice(price, fraction, 'fraction'),
})
