import { defineFunction } from '../../values/define-function.ts'
import { part } from '../../values/lambdas.ts'
import { LeftOut, type Value } from '../../values/value.ts'

export const reduce = defineFunction({
  name: 'REDUCE', takes: ['values', 'values', 'lambda'], gives: 'block', errors: 'swallowed',
  calculate: (desk, start, over, run) => {
    const block = desk.block(over)
    let sofar: Value = start instanceof LeftOut ? null : start
    for (let r = 0; r < block.rows; r++) for (let c = 0; c < block.columns; c++) sofar = run.run([sofar, part(over, block, r, c)])
    return sofar
  },
})
