import { defineFunction } from '../../values/define-function.ts'
import { fitting } from '../../values/text-length.ts'

export const concatenate = defineFunction({ name: 'CONCATENATE', takes: ['text*'], least: 1, errors: 'passed', calculate: (_, texts) => fitting(texts.join('')) })
