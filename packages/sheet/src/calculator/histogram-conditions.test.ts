import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 intersects a conditional reference before combining it with another histogram [cap:FN-FREQUENCY]', () => {
  const bins = 'FREQUENCY(A1:A7,A1:A7)'
  const choice = 'IF((' + bins + '-1)>0,1)'
  const average = 'AVERAGE(ABS(' + choice + '))'
  const sum = 'AVERAGE(ABS(' + choice + '+' + bins + '))'
  const book = worked({
    A1: 2,
    A2: 2,
    A3: 2,
    A4: 2,
    A5: 4,
    A6: 4,
    A7: 4,
    B1: { formula: average, kind: 'plain' },
    B2: { formula: sum, kind: 'plain' },
    B3: { formula: 'AVERAGE(ABS(' + bins + '+' + choice + '))', kind: 'plain' },
    B4: { formula: 'AVERAGE(IF(' + bins + '>0,1,0))', kind: 'plain' },
    C1: { formula: average, kind: 'dynamic' },
    C2: { formula: sum, kind: 'dynamic' },
    C3: { formula: 'AVERAGE(ABS(IF({TRUE,FALSE},1,0)))', kind: 'plain' },
  })
  expect(book.value('B1')).toBe(1)
  expect(book.values('B2', 'B3', 'B4')).toEqual([1.875, 1.875, 0.25])
  expect(book.values('C1', 'C2', 'C3')).toEqual([0.25, 1.125, 0.5])
})
