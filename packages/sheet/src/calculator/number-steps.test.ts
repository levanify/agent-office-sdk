import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 keeps signs and decimal significance at rounding boundaries [cap:FN-CEILING_PRECISE] [cap:FN-FLOOR_PRECISE] [cap:FN-ISO_CEILING]', () => {
  for (const name of ['CEILING.PRECISE', 'FLOOR.PRECISE', 'ISO.CEILING']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2,3', '"x"', '1,"bad"']) expect(result(args)).toBe('#VALUE!')
    expect(result('1,1/0')).toBe('#DIV/0!')
    expect(result('TRUE,FALSE')).toBe(0)
    expect(result('A1,2')).toBe(0)
    expect(result('"4.3",-2')).toBe(name === 'FLOOR.PRECISE' ? 4 : 6)
    expect(result('0.3,0.1')).toBeCloseTo(0.3, 14)
    expect(result('-0.3,-0.1')).toBeCloseTo(-0.3, 14)
    expect(result('3.1,')).toBe(name === 'FLOOR.PRECISE' ? 3 : 4)
  }
})

it('N05 preserves coercion and error boundaries in numeric transforms [cap:FN-EVEN] [cap:FN-ODD] [cap:FN-RADIANS] [cap:FN-DEGREES] [cap:FN-SQRTPI]', () => {
  for (const name of ['EVEN', 'ODD', 'RADIANS', 'DEGREES', 'SQRTPI']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2', '"x"']) expect(result(args)).toBe('#VALUE!')
    expect(result('NA()')).toBe('#N/A')
    expect(result('TRUE')).toBe(result('1'))
    expect(result('FALSE')).toBe(result('0'))
    expect(result('A1')).toBe(result('0'))
    expect(result('"4"')).toBe(result('4'))
  }
  expect(resultOfFormula('SQRTPI(-1)')).toBe('#NUM!')
  expect(resultOfFormula('DEGREES(1E308)')).toBe('#NUM!')
  expect(resultOfFormula('RADIANS(1E308)/1E306')).toBeCloseTo(1.74532925199433, 13)
  expect(resultOfFormula('DEGREES(PI())')).toBe(180)
  expect(resultOfFormula('RADIANS(180)')).toBe(Math.PI)
})

it('N05 recalculates array steps and parity [cap:FN-EVEN] [cap:FN-ODD] [cap:FN-CEILING_PRECISE] [cap:FN-FLOOR_PRECISE] [cap:FN-ISO_CEILING]', () => {
  const book = worked({ A1: 4.3, A2: -4.3, B1: '=EVEN(A1:A2)', C1: '=ODD(A1:A2)', D1: '=CEILING.PRECISE(A1:A2,2)', E1: '=FLOOR.PRECISE(A1:A2,2)', F1: '=ISO.CEILING(A1:A2,2)' })
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([-6, -5, -4, -6, -4])
  book.type({ A2: 4.3 })
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([6, 5, 6, 4, 6])
})
