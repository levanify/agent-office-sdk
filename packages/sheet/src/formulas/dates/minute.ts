import { clockOf } from '../../values/clock.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const minute = defineFunction({ name: 'MINUTE', takes: ['number'], errors: 'passed', calculate: (_, time) => clockOf(time)?.minute ?? failures.number })
