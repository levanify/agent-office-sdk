import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks matrix function boundaries [cap:FN-MUNIT] [cap:FN-MDETERM]', () => {
  for (const name of ['MUNIT', 'MDETERM']) {
    expect(resultOfFormula(name + '()')).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1,2)')).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1/0)')).toBe('#DIV/0!')
  }
  expect(resultOfFormula('MDETERM(A1:B2)', { A1: 1, A2: 2, B2: 3 })).toBe('#VALUE!')
  expect(resultOfFormula('MDETERM(MUNIT(12))')).toBe(1)
  expect(resultOfFormula('ROWS(MUNIT(3.9))')).toBe(3)
  expect(resultOfFormula('COLUMNS(MUNIT(3.9))')).toBe(3)
  expect(resultOfFormula('MUNIT(0.9)')).toBe('#VALUE!')
})

it('N12 recovers a blocked identity and clears the former matrix footprint [cap:FN-MUNIT] [cap:FN-MDETERM]', () => {
  const cells = worked({ A1: 3, B1: '=MUNIT(A1)', C2: 'busy', F1: '=MDETERM(B1#)', F2: '=SUM(B1#)' })
  expect(cells.values('B1', 'C2')).toEqual(['#SPILL!', 'busy'])
  cells.type({ C2: undefined })
  expect(cells.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'F1', 'F2')).toEqual([1, 0, 0, 0, 1, 0, 0, 0, 1, 1, 3])
  cells.type({ A1: 2 })
  expect(cells.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'F1', 'F2')).toEqual([1, 0, null, 0, 1, null, null, null, null, 1, 2])
})

it('N05 preserves an input through identity multiplication and tracks exchanged rows [cap:FN-MUNIT] [cap:FN-MDETERM]', () => {
  const cells = worked({ A1: 1, B1: 2, A2: 3, B2: 4, D1: '=MMULT(A1:B2,MUNIT(2))', G1: '=MDETERM(D1#)' })
  expect(cells.values('D1', 'E1', 'D2', 'E2', 'G1')).toEqual([1, 2, 3, 4, -2])
  cells.type({ A1: 3, B1: 4, A2: 1, B2: 2 })
  expect(cells.values('D1', 'E1', 'D2', 'E2', 'G1')).toEqual([3, 4, 1, 2, 2])
  cells.type({ B1: 6 })
  expect(cells.value('G1')).toBe(0)
})
