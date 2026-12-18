import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const covarianceS = defineFunction({
  name: 'COVARIANCE.S', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, xs, ys) => { const s = spreadOf(desk, xs, ys); return 'error' in s ? s : s.count < 2 ? failures.zero : s.xy / (s.count - 1) },
})
