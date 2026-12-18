import { defineFunction } from '../../values/define-function.ts'
import { rowPart, single } from '../../values/lambdas.ts'
import { Block } from '../../values/value.ts'

export const byrow = defineFunction({
  name: 'BYROW', takes: ['values', 'lambda'], gives: 'block', errors: 'swallowed',
  calculate: (desk, over, run) => {
    const block = desk.block(over), count = block.rows
    return new Block(count, 1, Array.from({ length: count }, (_, i) => single(run.run([rowPart(over, block, i)]), desk)))
  },
})
