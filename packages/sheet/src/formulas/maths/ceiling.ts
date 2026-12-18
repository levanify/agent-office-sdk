import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { stepsAbove } from '../../values/whole-steps.ts'

export const ceiling = defineFunction({ name: 'CEILING', takes: ['number', 'number'], errors: 'passed', calculate: (_, x, step) => (x === 0 || step === 0 ? 0 : x > 0 && step < 0 ? failures.number : stepsAbove(x, step)) })
