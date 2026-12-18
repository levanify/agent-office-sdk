import { defineFunction } from '../../values/define-function.ts'
import { toNumber } from '../../values/reading.ts'
import { eachValue } from '../../values/totals.ts'

export const count = defineFunction({
  name: 'COUNT', takes: ['values*'], least: 1, errors: 'swallowed',
  calculate: (desk, inputs) => {
    let found = 0
    for (const input of inputs) eachValue(desk, input, (value, inside) => { if (inside ? typeof value === 'number' : typeof toNumber(value, desk.date1904) === 'number') found++; return undefined })
    return found
  },
})
