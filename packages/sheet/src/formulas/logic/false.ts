import { defineFunction } from '../../values/define-function.ts'

export const false_ = defineFunction({ name: 'FALSE', takes: [], errors: 'passed', calculate: () => false })
