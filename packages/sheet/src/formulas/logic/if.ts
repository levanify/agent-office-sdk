import { defineFunction } from '../../values/define-function.ts'

export const if_ = defineFunction({
  name: 'IF', takes: ['truth', 'later', 'later?'], gives: 'range', errors: 'passed',
  calculate: (_, truth, yes, no) => (truth ? yes() : no === undefined ? false : no()),
})
