import { defineFunction } from '../../values/define-function.ts'

export const today = defineFunction({ name: 'TODAY', takes: [], errors: 'passed', asks: ['day'], calculate: (desk) => desk.today })
