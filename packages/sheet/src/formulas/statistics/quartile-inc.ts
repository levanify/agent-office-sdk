import { defineFunction } from '../../values/define-function.ts'
import { quartileOf } from '../../values/ranking.ts'

export const quartileInc = defineFunction({ name: 'QUARTILE.INC', takes: ['values', 'number'], errors: 'passed', calculate: quartileOf })
