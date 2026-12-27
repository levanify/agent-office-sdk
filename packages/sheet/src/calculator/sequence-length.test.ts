import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('S14 gives the last row of a list when the division falls just short of a whole number [cap:FN-SEQUENCE]', () => {
  const made = worked({ A1: 0.03, A2: 0.01, A3: 0.0025, C1: '=ROWS(SEQUENCE((A1-A2)/A3+1,,A2,A3))' })
  expect(made.value('C1')).toBe(9)
  made.type({ A1: 0.0299 })
  expect(made.value('C1')).toBe(8)
})
