import { defineFunction } from '../../values/define-function.ts'

export const true_ = defineFunction({ name: 'TRUE', takes: [], errors: 'passed', calculate: () => true })
