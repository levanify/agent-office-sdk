import { defineFunction } from '../../values/define-function.ts'
import { surelyCut } from '../../values/whole-steps.ts'

export const iseven = defineFunction({ name: 'ISEVEN', takes: ['strict'], errors: 'passed', calculate: (desk, x) => Math.abs(surelyCut(desk, x)) % 2 === 0 })
