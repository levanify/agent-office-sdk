import { defineFunction } from '../../values/define-function.ts'
import { Block, Lambda, Range, Several, failed, failures } from '../../values/value.ts'

export const columns = defineFunction({
  name: 'COLUMNS', takes: ['arrays'], errors: 'swallowed',
  calculate: (_, of) => (of instanceof Range || of instanceof Block ? of.columns : failed(of) ? of : of instanceof Several ? failures.reference : of instanceof Lambda ? failures.value : 1),
})
