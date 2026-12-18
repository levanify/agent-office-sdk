import { defineFunction } from '../../values/define-function.ts'
import { single } from '../../values/lambdas.ts'
import { Block, failures } from '../../values/value.ts'

const most = 1_048_576
export const makearray = defineFunction({
  name: 'MAKEARRAY', takes: ['number', 'number', 'lambda'], gives: 'block', errors: 'swallowed',
  calculate: (desk, down, across, run) => {
    const rows = Math.trunc(down), columns = Math.trunc(across)
    if (rows < 1 || columns < 1 || rows * columns > most) return failures.value
    return new Block(rows, columns, Array.from({ length: rows * columns }, (_, i) => single(run.run([Math.floor(i / columns) + 1, i % columns + 1]), desk)))
  },
})
