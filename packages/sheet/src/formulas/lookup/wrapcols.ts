import { defineFunction } from '../../values/define-function.ts'
import { wrapped } from '../../values/reshape.ts'

export const wrapcols = defineFunction({
  name: 'WRAPCOLS', takes: ['array', 'number', 'value??'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, from, count, padding) => wrapped(desk, 'columns', from, count, padding),
})
