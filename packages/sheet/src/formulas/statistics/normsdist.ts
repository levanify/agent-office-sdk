import { defineFunction } from '../../values/define-function.ts'
import { normalBelow } from '../../values/normal.ts'

export const normsdist = defineFunction({ name: 'NORMSDIST', takes: ['number'], errors: 'passed', calculate: (_, z) => normalBelow(z) })
