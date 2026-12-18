import { defineFunction } from '../../values/define-function.ts'
import { deviation, numbersIn } from '../../values/samples.ts'

export const stdevp = defineFunction({ name: 'STDEVP', takes: ['values*'], least: 1, errors: 'passed', calculate: (desk, inputs) => deviation(numbersIn(desk, inputs), 'population') })
