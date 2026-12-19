import { defineFunction } from '../../values/define-function.ts'
import { failed, failures, Range, Several } from '../../values/value.ts'

export const areas = defineFunction({
  name: 'AREAS', takes: ['arrays'], errors: 'swallowed', asks: ['places'],
  calculate: (_, of) => of instanceof Range ? 1 : of instanceof Several ? of.ranges.length : failed(of) ? of : failures.value,
})
