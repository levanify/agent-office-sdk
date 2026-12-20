import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const unicode = defineFunction({
  name: 'UNICODE', takes: ['text'], errors: 'passed',
  calculate: (_, text) => {
    const point = text.codePointAt(0)
    return point === undefined || (point >= 0xd800 && point <= 0xdfff) ? failures.value : point
  },
})
