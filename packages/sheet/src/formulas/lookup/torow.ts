import { defineFunction } from '../../values/define-function.ts'
import { inOneLine } from '../../values/one-line.ts'
import { Block } from '../../values/value.ts'

export const torow = defineFunction({
  name: 'TOROW', takes: ['array', 'number?', 'truth?'], gives: 'block', errors: 'swallowed',
  calculate: (desk, from, leavesOut = 0, byColumn = false) => { const found = inOneLine(desk, from, leavesOut, byColumn); return 'error' in found ? found : new Block(1, found.length, found) },
})
