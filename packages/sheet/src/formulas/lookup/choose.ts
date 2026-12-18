import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const choose = defineFunction({
  name: 'CHOOSE', takes: ['number', 'later*'], least: 2, gives: 'range', errors: 'passed',
  calculate: (_, which, choices) => (which < 1 ? failures.value : choices[Math.trunc(which) - 1]?.() ?? (which >= choices.length + 1 ? failures.value : null)),
})
