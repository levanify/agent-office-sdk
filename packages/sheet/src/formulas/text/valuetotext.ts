import { defineFunction } from '../../values/define-function.ts'
import { renderedValue } from '../../values/rendered-value.ts'
import { fitting } from '../../values/text-length.ts'
import { failures } from '../../values/value.ts'

export const valuetotext = defineFunction({
  name: 'VALUETOTEXT', takes: ['value', 'number??'], errors: 'swallowed',
  calculate: (_, value, format = 0) => format === 0 || format === 1 ? fitting(renderedValue(value, format === 1)) : failures.value,
})
