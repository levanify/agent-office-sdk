import { defineFunction } from '../../values/define-function.ts'
import { LeftOut } from '../../values/value.ts'

export const isomitted = defineFunction({
  name: 'ISOMITTED',
  takes: ['values'],
  errors: 'swallowed',
  calculate: (_, given) => given instanceof LeftOut,
})
