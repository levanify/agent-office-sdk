import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const intercept = defineFunction({
  name: 'INTERCEPT', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, ys, xs) => { const s = spreadOf(desk, xs, ys); return 'error' in s ? s : s.xx === 0 ? failures.zero : s.meanY - s.xy / s.xx * s.meanX },
})
