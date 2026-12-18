import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const randbetween = defineFunction({
  name: 'RANDBETWEEN', takes: ['strict', 'strict'], errors: 'passed', moves: 'at random',
  calculate: (desk, from, to) => { const least = Math.ceil(from), most = Math.floor(to); return from > to ? failures.number : least >= most ? least : least + Math.floor(desk.random() * (most - least + 1)) },
})
