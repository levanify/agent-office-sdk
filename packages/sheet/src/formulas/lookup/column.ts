import { defineFunction } from '../../values/define-function.ts'
import { Block } from '../../values/value.ts'

export const column = defineFunction({
  name: 'COLUMN', takes: ['range??'], gives: 'block', errors: 'passed', asks: ['places'],
  calculate: (desk, of) => (of === undefined ? desk.column : of.columns === 1 ? of.fromColumn : new Block(1, of.columns, Array.from({ length: of.columns }, (_, i) => of.fromColumn + i))),
})
