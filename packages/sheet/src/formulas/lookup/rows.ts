import { defineFunction } from '../../values/define-function.ts'
import { Block, Lambda, Range, Several, failed, failures } from '../../values/value.ts'

export const rows = defineFunction({
  name: 'ROWS', takes: ['arrays'], errors: 'swallowed',
  calculate: (_, of) => (of instanceof Range || of instanceof Block ? of.rows : failed(of) ? of : of instanceof Several ? failures.reference : of instanceof Lambda ? failures.value : 1),
})
