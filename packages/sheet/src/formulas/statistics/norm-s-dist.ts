import { defineFunction } from '../../values/define-function.ts'
import { normalBelow, normalDensity } from '../../values/normal.ts'

export const normSDist = defineFunction({ name: 'NORM.S.DIST', takes: ['number', 'truth'], errors: 'passed', calculate: (_, z, whole) => (whole ? normalBelow(z) : normalDensity(z)) })
