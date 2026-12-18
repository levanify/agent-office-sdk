import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const choose = defineFunction({
  name: 'CHOOSE', takes: ['number', 'later*'], least: 2, gives: 'range', errors: 'passed',
  calculate: (_, which, choices) => { const choice = choices[Math.trunc(which) - 1]; return which < 1 || choice === undefined ? failures.value : choice() },
})
