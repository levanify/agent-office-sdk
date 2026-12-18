import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const rsq = defineFunction({
  name: 'RSQ', takes: ['array', 'array'], errors: 'passed',
  calculate: (_, ys, xs) => { const s = spreadOf(xs, ys); return 'error' in s ? s : s.xx === 0 || s.yy === 0 ? failures.zero : s.xy * s.xy / (s.xx * s.yy) },
})
