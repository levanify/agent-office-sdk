import { largest } from '../../model/extremes.ts'
import type { Scalar } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { part, single } from '../../values/lambdas.ts'
import { Block, Lambda, failures } from '../../values/value.ts'

export const map = defineFunction({
  name: 'MAP', takes: ['values*'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, inputs) => {
    const run = inputs.at(-1), over = inputs.slice(0, -1)
    if (!(run instanceof Lambda)) return failures.value
    const blocks = over.map((x) => desk.block(x)), rows = largest(blocks.map((b) => b.rows), 0), columns = largest(blocks.map((b) => b.columns), 0), values: Scalar[] = []
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) values.push(single(run.run(blocks.map((b, i) => r < b.rows && c < b.columns ? part(over[i] ?? null, b, r, c) : failures.missing)), desk))
    return new Block(rows, columns, values)
  },
})
