import { refuse } from '@office/core'
import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { situations, type Situation } from './two-people.ts'

const plan = calculated(writtenWorkbook({
  sheets: { Plan: {
    A1: 'Revenue, $ in millions', A2: 'Region', B2: 'FY25', C2: 'FY26', A3: 'EMEA', B3: 100, C3: 110, A4: 'AMER', B4: 200, C4: 230, A7: 'Revenue', B7: '=SUM(B3:B6)', C7: '=SUM(C3:C6)',
    A8: 'Cost of sales', B8: 40, C8: 45, A9: 'Operating cost', B9: 60, C9: 66, A11: 'Costs', B11: '=SUM(B8:B10)', C11: '=SUM(C8:C10)', A12: 'Profit', B12: '=B7-B11', C12: '=C7-C11',
    A14: 'Headcount', A15: 'Team', B15: 'FY25', C15: 'FY26', A16: 'Staff', B16: 12, C16: 14, A17: 'Sites', B17: 3, C17: 3, A18: 'People', B18: '=SUM(B16:B17)', C18: '=SUM(C16:C17)',
  } },
  names: { AllRevenue: 'Plan!$B$3:$C$6' },
}))
function isAsked(first: Situation['one'], second: Situation['one']): boolean {
  const file = openSheet(plan), before = done(file.request(first, contextOf('u_1', 'a'), atNine)), mine = done(openSheet(plan).request(second, contextOf('u_2', 'b'), atNine))
  return 'refusal' in file.accept(mine.edits, atNine, { allow: (touches) => (file.clashes(touches, before.touched) ? refuse('changed_since', 'Somebody else has changed this') : undefined) })
}

describe('two people change one plan, and neither has seen what the other did', () => {
  const all = situations()
  it('E03 has the 65 situations that the rule was tried on', () => { expect(all).toHaveLength(65) })
  for (const { says, one, other, asks, gap = 'E03' } of all) it(`${gap} ${asks ? 'asks' : 'saves both'}: ${says}`, () => {
    expect([isAsked(one, other), isAsked(other, one)]).toEqual([asks, asks])
  })
})
