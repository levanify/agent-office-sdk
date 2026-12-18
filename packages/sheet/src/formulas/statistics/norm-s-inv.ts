import { defineFunction } from '../../values/define-function.ts'
import { normalPoint } from '../../values/normal.ts'
import { failures } from '../../values/value.ts'

export const normSInv = defineFunction({ name: 'NORM.S.INV', takes: ['number'], errors: 'passed', calculate: (_, below) => (below > 0 && below < 1 ? normalPoint(below) : failures.number) })
