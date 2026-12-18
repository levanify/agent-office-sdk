import { defineFunction } from '../../values/define-function.ts'
import { Block } from '../../values/value.ts'

export const row = defineFunction({
  name: 'ROW', takes: ['range??'], gives: 'block', errors: 'passed', asks: ['places'],
  calculate: (desk, of) => (of === undefined ? desk.row : of.rows === 1 ? of.fromRow : new Block(of.rows, 1, Array.from({ length: of.rows }, (_, i) => of.fromRow + i))),
})
