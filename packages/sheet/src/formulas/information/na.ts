import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const na = defineFunction({ name: 'NA', takes: [], errors: 'passed', calculate: () => failures.missing })
