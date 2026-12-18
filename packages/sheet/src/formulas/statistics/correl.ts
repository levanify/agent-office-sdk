import { defineFunction } from '../../values/define-function.ts'
import { spreadOf } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const correl = defineFunction({
  name: 'CORREL', takes: ['array', 'array'], errors: 'passed',
  calculate: (_, xs, ys) => { const s = spreadOf(xs, ys); return 'error' in s ? s : s.xx === 0 || s.yy === 0 ? failures.zero : s.xy / Math.sqrt(s.xx * s.yy) },
})
