import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { surelyCut } from '../../values/whole-steps.ts'

export const quotient = defineFunction({ name: 'QUOTIENT', takes: ['strict', 'strict'], errors: 'passed', calculate: (desk, x, by) => (by === 0 ? failures.zero : surelyCut(desk, x / by)) })
