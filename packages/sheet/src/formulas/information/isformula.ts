import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { Block } from '../../values/value.ts'

export const isformula = defineFunction({
  name: 'ISFORMULA', takes: ['range'], errors: 'swallowed',
  calculate: (desk, of) => {
    const { rows, columns } = desk.extent(of), found = made(desk, rows, columns, (r, c) => desk.about(of, r, c).formula !== undefined)
    return of.single ? found.at(0, 0) : new Block(of.rows, of.columns, found.values, { rows, columns, rest: false })
  },
})
