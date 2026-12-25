import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { part, single } from '../../values/lambdas.ts'
import { Block, LeftOut } from '../../values/value.ts'

export const scan = defineFunction({
  name: 'SCAN',
  takes: ['values', 'values', 'lambda'],
  gives: 'block',
  errors: 'swallowed',
  calculate: (desk, start, over, run) => {
    const block = desk.block(over),
      values: Scalar[] = []
    let sofar = start instanceof LeftOut ? null : desk.one(start),
      begun = !(start instanceof LeftOut)
    for (let r = 0; r < block.rows; r++)
      for (let c = 0; c < block.columns; c++) {
        sofar = begun ? single(run.run([sofar, part(over, block, r, c)]), desk) : block.at(r, c)
        begun = true
        values.push(sofar)
      }
    return new Block(block.rows, block.columns, values)
  },
})
