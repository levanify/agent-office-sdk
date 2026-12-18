import { defineFunction } from '../../values/define-function.ts'
import { variance, numbersIn } from '../../values/samples.ts'

export const varP = defineFunction({ name: 'VAR.P', takes: ['values*'], least: 1, errors: 'passed', calculate: (desk, inputs) => variance(numbersIn(desk, inputs), 'population') })
