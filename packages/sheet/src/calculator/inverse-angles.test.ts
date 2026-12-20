import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 rejects invalid directions and preserves angle boundaries [cap:FN-ACOS] [cap:FN-ASIN] [cap:FN-ATAN] [cap:FN-ACOT] [cap:FN-ATAN2]', () => {
  for (const name of ['ACOS', 'ASIN', 'ATAN', 'ACOT', 'ATAN2']) {
    const result = (first: string) => resultOfFormula(name + '(' + first + (name === 'ATAN2' ? ',1)' : ')'))
    expect(resultOfFormula(name + '()')).toBe('#VALUE!')
    expect(resultOfFormula(name + '(1,2,3)')).toBe('#VALUE!')
    expect(result('NA()')).toBe('#N/A')
    expect(result('"x"')).toBe('#VALUE!')
    expect(result('"1"')).toBe(result('TRUE'))
    expect(result('FALSE')).toBe(result('A1'))
  }
  for (const name of ['ACOS', 'ASIN']) {
    expect(resultOfFormula(name + '(-1.00000001)')).toBe('#NUM!')
    expect(resultOfFormula(name + '(1.00000001)')).toBe('#NUM!')
  }
  expect(resultOfFormula('ATAN2(0,0)')).toBe('#DIV/0!')
  expect(resultOfFormula('ATAN2(1)')).toBe('#VALUE!')
  expect(resultOfFormula('ATAN2(1,NA())')).toBe('#N/A')
  expect(resultOfFormula('ACOT(1E200)*1E200')).toBeCloseTo(1, 14)
  expect(resultOfFormula('ASIN(1E-100)*1E100')).toBeCloseTo(1, 14)
})

it('N05 updates direction arrays and retains complex quadrants [cap:FN-ACOS] [cap:FN-ASIN] [cap:FN-ATAN] [cap:FN-ACOT] [cap:FN-ATAN2]', () => {
  const book = worked({ A1: 1, A2: -1, B1: '=DEGREES(ACOS(A1:A2))', C1: '=DEGREES(ASIN(A1:A2))', D1: '=DEGREES(ATAN(A1:A2))', E1: '=DEGREES(ACOT(A1:A2))', F1: '=DEGREES(ATAN2(A1:A2,1))' })
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([180, -90, -45, 135, 135])
  book.type({ A2: 1 })
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([0, 90, 45, 45, 45])
  expect(resultOfFormula('DEGREES(IMARGUMENT("-1-i"))')).toBe(-135)
})
