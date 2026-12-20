import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=ROUND(SINH(A1),8)', '=ROUND(COSH(A1),8)', '=ROUND(TANH(A1),8)', '=ROUND(COTH(A1),8)', '=ROUND(CSCH(A1),8)', '=ROUND(SECH(A1),8)', '=ROUND(ASINH(A1),8)', '=ROUND(ACOSH(A1+1),8)', '=ROUND(ATANH(A1),8)', '=ROUND(ACOTH(A1+1),8)'] as const
const original = [0.52109531, 1.12762597, 0.46211716, 2.16395341, 1.91903475, 0.88681888, 0.48121183, 0.96242365, 0.54930614, 0.80471896] as const
const updated = [0.25261232, 1.0314131, 0.24491866, 4.08298817, 3.95863516, 0.96954363, 0.24746646, 0.69314718, 0.25541281, 1.09861229] as const

const row = { names: ['SINH', 'COSH', 'TANH', 'COTH', 'CSCH', 'SECH', 'ASINH', 'ACOSH', 'ATANH', 'ACOTH'], formulas, original, updated, end: 'K1', prefixed: /(ACOTH|COTH|CSCH|SECH)\(/ }

it('N05 recalculates hyperbolic results on XLSX reopen [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent hyperbolic edits in an independent copy [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
