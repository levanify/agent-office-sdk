import { defineFunction } from '../../values/define-function.ts'
import { raised } from '../../values/powers.ts'

export const power = defineFunction({ name: 'POWER', takes: ['number', 'number'], errors: 'passed', calculate: (_, x, by) => raised(x, by) })
