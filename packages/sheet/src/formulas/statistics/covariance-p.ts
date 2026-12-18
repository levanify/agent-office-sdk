import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'

export const covarianceP = defineFunction({
  name: 'COVARIANCE.P', takes: ['array', 'array'], errors: 'passed',
  calculate: (_, xs, ys) => { const s = spreadOf(xs, ys); return 'error' in s ? s : s.xy / s.count },
})
