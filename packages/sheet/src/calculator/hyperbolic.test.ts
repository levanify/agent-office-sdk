import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 handles hyperbolic input boundaries and errors [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', () => {
  for (const name of ['SINH', 'COSH', 'TANH', 'COTH', 'CSCH', 'SECH', 'ASINH', 'ACOSH', 'ATANH', 'ACOTH']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2', '"x"']) expect(result(args)).toBe('#VALUE!')
    expect(result('NA()')).toBe('#N/A')
    expect(result('TRUE')).toBe(result('1'))
    expect(result('FALSE')).toBe(result('0'))
    expect(result('A1')).toBe(result('0'))
    expect(result('"2"')).toBe(result('2'))
  }
  for (const name of ['COTH', 'CSCH', 'SECH']) {
    expect(resultOfFormula(name + '(134217728)')).toBe('#NUM!')
    expect(resultOfFormula(name + '(-134217728)')).toBe('#NUM!')
  }
  for (const name of ['COTH', 'CSCH']) expect(resultOfFormula(name + '(0)')).toBe('#DIV/0!')
  for (const name of ['SINH', 'COSH']) expect(resultOfFormula(name + '(711)')).toBe('#NUM!')
  for (const name of ['ATANH', 'ACOTH']) {
    expect(resultOfFormula(name + '(1)')).toBe('#NUM!')
    expect(resultOfFormula(name + '(-1)')).toBe('#NUM!')
  }
  expect(resultOfFormula('ACOSH(0.99)')).toBe('#NUM!')
  expect(resultOfFormula('ACOTH(0)')).toBe('#NUM!')
  expect(resultOfFormula('ATANH(-2)')).toBe('#NUM!')
  expect(resultOfFormula('TANH(-1E200)')).toBe(-1)
})

it('N05 recalculates hyperbolic arrays across zero [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', () => {
  const cells = worked({ A1: 2, A2: 0, B1: '=SINH(A1:A2)', C1: '=COSH(A1:A2)', D1: '=TANH(A1:A2)', E1: '=COTH(A1:A2)', F1: '=CSCH(A1:A2)', G1: '=SECH(A1:A2)', H1: '=ASINH(A1:A2)', I1: '=ACOSH(A1:A2)', J1: '=ATANH(A1:A2)', K1: '=ACOTH(A1:A2)' })
  const row = () => cells.values('B2', 'C2', 'D2', 'E2', 'F2', 'G2', 'H2', 'I2', 'J2', 'K2')
  expect(row()).toEqual([0, 1, 0, '#DIV/0!', '#DIV/0!', 1, 0, '#NUM!', 0, '#NUM!'])
  cells.type({ A2: 2 })
  expect(row()).toEqual(cells.values('B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'I1', 'J1', 'K1'))
})
