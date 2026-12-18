import type { ErrorCode } from '../../model/cell.ts'
import { defineFunction } from '../../values/define-function.ts'
import { codeOf, failures } from '../../values/value.ts'

const codes: readonly ErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#CALC!']
export const errorType = defineFunction({
  name: 'ERROR.TYPE', takes: ['value'], errors: 'swallowed',
  calculate: (_, value) => { const code = codeOf(value), at = code === undefined ? -1 : codes.indexOf(code); return at < 0 ? failures.missing : at + 1 },
})
