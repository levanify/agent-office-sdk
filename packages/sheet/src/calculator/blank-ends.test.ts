import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const list = (formula: string): { readonly formula: string; readonly kind: 'dynamic' } => ({
  formula,
  kind: 'dynamic',
})

it('S14 takes a blank sort column below the used cells as no column [cap:FN-SORT]', () => {
  const made = worked({ A1: 2, A2: 1, C1: list('=SORT(A1:A2,A8:A9)') })
  expect(made.value('C1')).toBe('#VALUE!')
})
it('S14 keeps the errors at the end of a list when it trims blanks [cap:FN-TRIMRANGE]', () => {
  const made = worked({ A1: 1, C1: '=ROWS(TRIMRANGE(IPMT(0,2.9,1,-1,A1,A1:A7)))' })
  expect(made.value('C1')).toBe(7)
})
