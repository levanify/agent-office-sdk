import { defineFunction } from '../../values/define-function.ts'
import { surelyCut } from '../../values/whole-steps.ts'

export const isodd = defineFunction({ name: 'ISODD', takes: ['strict'], errors: 'passed', calculate: (desk, x) => Math.abs(surelyCut(desk, x)) % 2 === 1 })
