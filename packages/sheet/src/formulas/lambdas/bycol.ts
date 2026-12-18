import { defineFunction } from '../../values/define-function.ts'
import { columnPart, single } from '../../values/lambdas.ts'
import { Block } from '../../values/value.ts'

export const bycol = defineFunction({
  name: 'BYCOL', takes: ['values', 'lambda'], gives: 'block', errors: 'swallowed',
  calculate: (desk, over, run) => {
    const block = desk.block(over), count = block.columns
    return new Block(1, count, Array.from({ length: count }, (_, i) => single(run.run([columnPart(over, block, i)]), desk)))
  },
})
