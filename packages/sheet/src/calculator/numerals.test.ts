import { expect, it } from 'vitest'
import { numeralExamples } from './numeral-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 renders classic and concise Roman numerals [cap:FN-ROMAN]', () => {
  for (const [formula, answer] of numeralExamples.ROMAN) expect(resultOfFormula(formula), formula).toBe(answer)
  expect(resultOfFormula('ROMAN(499,TRUE)')).toBe('CDXCIX')
  expect(resultOfFormula('ROMAN(499,FALSE)')).toBe('ID')
  expect(resultOfFormula('ROMAN(19.8)')).toBe('XIX')
})

it('N05 reads decimal values from Roman numerals [cap:FN-ARABIC]', () => {
  for (const [formula, answer] of numeralExamples.ARABIC) expect(resultOfFormula(formula), formula).toBe(answer)
  expect(resultOfFormula('ARABIC("  -mmXI  ")')).toBe(-2011)
  expect(resultOfFormula('ARABIC(REPT("M",255))')).toBe(255000)
  expect(resultOfFormula('ARABIC(A1)')).toBe(0)
})

it('N05 checks numeral argument boundaries [cap:FN-ROMAN] [cap:FN-ARABIC]', () => {
  for (const formula of ['ROMAN()', 'ROMAN(-1)', 'ROMAN(4000)', 'ROMAN(9,-1)', 'ROMAN(9,5)', 'ROMAN(9,0,1)', 'ROMAN("x")', 'ARABIC()', 'ARABIC(1)', 'ARABIC("V",1)', 'ARABIC("XI?")', 'ARABIC(REPT("M",256))']) {
    expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  }
  expect(resultOfFormula('ROMAN(1,NA())')).toBe('#N/A')
  expect(resultOfFormula('ARABIC(1/0)')).toBe('#DIV/0!')
})

it('N12 recalculates numeral arrays across all five forms [cap:FN-ROMAN] [cap:FN-ARABIC]', () => {
  const cells = worked({ A1: 499, B1: '=ROMAN(A1,{0,1,2,3,4})', B2: '=ARABIC(B1#)' })
  expect(cells.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual(['CDXCIX', 'LDVLIV', 'XDIX', 'VDIV', 'ID'])
  expect(cells.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([499, 499, 499, 499, 499])
  cells.type({ A1: 999 })
  expect(cells.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([999, 999, 999, 999, 999])
  for (let form = 0; form <= 4; form++) {
    expect(resultOfFormula('SUM(--(ARABIC(ROMAN(SEQUENCE(4000,1,0),' + form + '))=SEQUENCE(4000,1,0)))')).toBe(4000)
  }
})
