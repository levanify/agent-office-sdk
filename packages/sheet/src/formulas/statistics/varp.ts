import { defineFunction } from '../../values/define-function.ts'
import { variance, numbersIn } from '../../values/samples.ts'

export const varp = defineFunction({ name: 'VARP', takes: ['values*'], least: 1, errors: 'passed', calculate: (desk, inputs) => variance(numbersIn(desk, inputs), 'population') })
