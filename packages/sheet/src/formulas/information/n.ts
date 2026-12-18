import { defineFunction } from '../../values/define-function.ts'
import { eachOrFirst } from '../../values/first-value.ts'
import { isFailure } from '../../values/value.ts'

export const n = defineFunction({ name: 'N', takes: ['values'], errors: 'passed', calculate: (desk, of) => eachOrFirst(desk, of, (value) => (typeof value === 'number' || isFailure(value) ? value : value === true ? 1 : 0)) })
