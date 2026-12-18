import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const slope = defineFunction({
  name: 'SLOPE', takes: ['array', 'array'], errors: 'passed',
  calculate: (_, ys, xs) => { const s = spreadOf(xs, ys); return 'error' in s ? s : s.xx === 0 ? failures.zero : s.xy / s.xx },
})
