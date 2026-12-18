import { clockOf } from '../../values/clock.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const second = defineFunction({ name: 'SECOND', takes: ['number'], errors: 'passed', calculate: (_, time) => clockOf(time)?.second ?? failures.number })
