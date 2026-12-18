import { defineFunction } from '../../values/define-function.ts'
import { eachOrFirst } from '../../values/first-value.ts'
import { isFailure } from '../../values/value.ts'

export const t = defineFunction({ name: 'T', takes: ['values'], errors: 'passed', calculate: (desk, of) => eachOrFirst(desk, of, (value) => (typeof value === 'string' || isFailure(value) ? value : '')) })
