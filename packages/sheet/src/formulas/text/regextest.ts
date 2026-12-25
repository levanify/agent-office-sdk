import { defineFunction } from '../../values/define-function.ts'
import { searched } from '../../values/regex.ts'

export const regextest = defineFunction({
  name: 'REGEXTEST',
  takes: ['text', 'text', 'number??'],
  errors: 'passed',
  calculate: (desk, text, pattern, sensitivity = 0) =>
    searched(desk, text, pattern, sensitivity, ({ matcher }) => matcher.find(0) !== undefined),
})
