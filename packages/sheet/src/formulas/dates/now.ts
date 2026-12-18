import { defineFunction } from '../../values/define-function.ts'

export const now = defineFunction({ name: 'NOW', takes: [], errors: 'passed', asks: ['day'], calculate: (desk) => desk.now })
