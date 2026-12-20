import { defineFunction } from '../../values/define-function.ts'
import { normalArea } from '../../values/normal.ts'

export const gauss = defineFunction({
  name: 'GAUSS', takes: ['number'], errors: 'passed',
  calculate: (_, z) => normalArea(z),
})
