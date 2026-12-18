import { defineFunction } from '../../values/define-function.ts'

export const rand = defineFunction({ name: 'RAND', takes: [], errors: 'passed', moves: 'at random', calculate: (desk) => desk.random() })
