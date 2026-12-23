import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const legacy = (formula: string): { readonly formula: string; readonly kind: 'plain' } => ({ formula, kind: 'plain' })
const bins = 'FREQUENCY(A1:A4,A1:A4)'
const data = { A1: 2, A2: 2, A3: 2, A4: 3 }

it('N05 counts the overflow bin through ABS in ordinary formulas [cap:FN-FREQUENCY]', () => {
  const book = worked({
    ...data,
    B1: legacy('COUNT(ABS(' + bins + '))'),
    B2: legacy('SUM(IF(' + bins + '>0,1,0))'),
    B3: legacy('AVERAGE(-' + bins + ')'),
    B4: legacy('SUM(ABS(A1:A4))'),
    B5: legacy('COUNT(ABS(@' + bins + '))'),
  })
  expect(book.value('B1')).toBe(5)
  expect(book.values('B2', 'B3', 'B4', 'B5')).toEqual([2, -0.8, 3, 1])
  book.type({ A3: 4 })
  expect(book.value('B2')).toBe(3)
})

it('N05 binds the full FREQUENCY count to a local name [cap:FN-LET]', () => {
  const book = worked({ ...data, B1: legacy('LET(size,COUNT(ABS(' + bins + ')),size)') })
  expect(book.value('B1')).toBe(5)
})

it('N05 passes the full FREQUENCY count to a local lambda [cap:FN-LAMBDA]', () => {
  const book = worked({ ...data, B1: legacy('LET(f,LAMBDA(n,n*2),f(COUNT(ABS(' + bins + '))))') })
  expect(book.value('B1')).toBe(10)
})
