import { defineFunction } from '../../values/define-function.ts'
import { Block, Lambda, Range, Several, isFailure } from '../../values/value.ts'

export const type = defineFunction({
  name: 'TYPE', takes: ['values'], errors: 'swallowed',
  calculate: (desk, of) => {
    if (of instanceof Lambda) return 128
    if (of instanceof Block || of instanceof Several || of instanceof Range && !of.single && !desk.plainFormula) return 64
    const value = desk.one(of)
    return isFailure(value) ? 16 : typeof value === 'string' ? 2 : typeof value === 'boolean' ? 4 : 1
  },
})
