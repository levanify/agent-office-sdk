import { defineFunction } from '../../values/define-function.ts'
import { part } from '../../values/lambdas.ts'
import { LeftOut, type Value } from '../../values/value.ts'

export const reduce = defineFunction({
  name: 'REDUCE',
  takes: ['values', 'values', 'lambda'],
  gives: 'block',
  errors: 'swallowed',
  calculate: (desk, start, over, run) => {
    const block = desk.block(over)
    let sofar: Value = start instanceof LeftOut ? null : start,
      begun = !(start instanceof LeftOut)
    for (let r = 0; r < block.rows; r++)
      for (let c = 0; c < block.columns; c++) {
        const next = part(over, block, r, c)
        sofar = begun ? run.run([sofar, next]) : next
        begun = true
      }
    return sofar
  },
})
