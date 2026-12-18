import { defineFunction } from '../../values/define-function.ts'
import { eachValue } from '../../values/totals.ts'

export const counta = defineFunction({
  name: 'COUNTA', takes: ['values*'], least: 1, errors: 'swallowed',
  calculate: (desk, inputs) => {
    let found = 0
    for (const input of inputs) eachValue(desk, input, (value, inside) => { if (!inside || value !== null) found++; return undefined })
    return found
  },
})
