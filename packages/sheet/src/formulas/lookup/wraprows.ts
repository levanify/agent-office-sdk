import { defineFunction } from '../../values/define-function.ts'
import { wrapped } from '../../values/reshape.ts'

export const wraprows = defineFunction({
  name: 'WRAPROWS', takes: ['array', 'number', 'value??'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, from, count, padding) => wrapped(desk, 'rows', from, count, padding),
})
