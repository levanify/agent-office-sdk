import { defineFunction } from '../../values/define-function.ts'

export const rand = defineFunction({ name: 'RAND', takes: [], errors: 'passed', asks: ['draws'], calculate: (desk) => desk.random() })
