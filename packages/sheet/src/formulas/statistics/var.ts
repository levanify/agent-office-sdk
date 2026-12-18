import { defineFunction } from '../../values/define-function.ts'
import { variance, numbersIn } from '../../values/samples.ts'

export const var_ = defineFunction({ name: 'VAR', takes: ['values*'], least: 1, errors: 'passed', calculate: (desk, inputs) => variance(numbersIn(desk, inputs), 'sample') })
