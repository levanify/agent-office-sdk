import { defineFunction } from '../../values/define-function.ts'

export const today = defineFunction({ name: 'TODAY', takes: [], errors: 'passed', moves: 'with the day', calculate: (desk) => desk.today })
