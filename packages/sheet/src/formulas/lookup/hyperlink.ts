import { defineFunction } from '../../values/define-function.ts'

export const hyperlink = defineFunction({ name: 'HYPERLINK', takes: ['text', 'value?'], errors: 'swallowed', calculate: (_, address, shown) => (shown === undefined ? address : shown) })
