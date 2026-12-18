import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { stepsBelow } from '../../values/whole-steps.ts'

export const floor = defineFunction({ name: 'FLOOR', takes: ['number', 'number'], errors: 'passed', calculate: (_, x, step) => (x === 0 ? 0 : step === 0 ? failures.zero : x > 0 && step < 0 ? failures.number : stepsBelow(x, step)) })
