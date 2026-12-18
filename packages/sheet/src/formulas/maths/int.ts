import { defineFunction } from '../../values/define-function.ts'
import { wholeBelow } from '../../values/whole-steps.ts'

export const int = defineFunction({ name: 'INT', takes: ['number'], errors: 'passed', calculate: (_, x) => wholeBelow(x) })
