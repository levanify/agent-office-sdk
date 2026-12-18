import { defineFunction } from '../../values/define-function.ts'
import { codeOf } from '../../values/value.ts'

export const ifna = defineFunction({ name: 'IFNA', takes: ['value', 'later'], errors: 'swallowed', calculate: (_, value, instead) => (codeOf(value) === '#N/A' ? instead() : value) })
