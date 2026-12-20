import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks circular function boundaries [cap:FN-SIN] [cap:FN-COS] [cap:FN-TAN] [cap:FN-COT] [cap:FN-CSC] [cap:FN-SEC]', () => {
  for (const name of ['SIN', 'COS', 'TAN', 'COT', 'CSC', 'SEC']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2', '"x"']) expect(result(args)).toBe('#VALUE!')
    expect(result('NA()')).toBe('#N/A')
    expect(result('TRUE')).toBe(result('1'))
    expect(result('FALSE')).toBe(result('0'))
    expect(result('A1')).toBe(result('0'))
    expect(result('"2"')).toBe(result('2'))
  }
  for (const name of ['COT', 'CSC', 'SEC']) {
    expect(resultOfFormula(name + '(134217728)')).toBe('#NUM!')
    expect(resultOfFormula(name + '(-134217728)')).toBe('#NUM!')
  }
  for (const name of ['COT', 'CSC']) expect(resultOfFormula(name + '(0)')).toBe('#DIV/0!')
})

it('N05 recalculates circular arrays across a singularity [cap:FN-SIN] [cap:FN-COS] [cap:FN-TAN] [cap:FN-COT] [cap:FN-CSC] [cap:FN-SEC]', () => {
  const cells = worked({ A1: 1, A2: 0, B1: '=SIN(A1:A2)', C1: '=COS(A1:A2)', D1: '=TAN(A1:A2)', E1: '=COT(A1:A2)', F1: '=CSC(A1:A2)', G1: '=SEC(A1:A2)' })
  const row = () => cells.values('B2', 'C2', 'D2', 'E2', 'F2', 'G2')
  expect(row()).toEqual([0, 1, 0, '#DIV/0!', '#DIV/0!', 1])
  cells.type({ A2: 1 })
  expect(row()).toEqual(cells.values('B1', 'C1', 'D1', 'E1', 'F1', 'G1'))
})
