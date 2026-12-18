import { defineFunction } from '../../values/define-function.ts'
import { quartileOf } from '../../values/ranking.ts'

export const quartile = defineFunction({ name: 'QUARTILE', takes: ['values', 'number'], errors: 'passed', calculate: quartileOf })
