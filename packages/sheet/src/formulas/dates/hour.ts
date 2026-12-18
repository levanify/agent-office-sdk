import { clockOf } from '../../values/clock.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const hour = defineFunction({ name: 'HOUR', takes: ['number'], errors: 'passed', calculate: (_, time) => clockOf(time)?.hour ?? failures.number })
