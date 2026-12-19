import { defineFunction } from '../../values/define-function.ts'
import { selected } from '../../values/reshape.ts'

export const chooserows = defineFunction({
  name: 'CHOOSEROWS', takes: ['array', 'array*'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, from, indices) => selected(desk, 'rows', from, indices),
})
