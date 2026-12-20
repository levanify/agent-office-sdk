import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks paired sum boundaries [cap:FN-SUMX2MY2] [cap:FN-SUMX2PY2] [cap:FN-SUMXMY2]', () => {
  for (const name of ['SUMX2MY2', 'SUMX2PY2', 'SUMXMY2']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1', '1,2,3']) expect(result(args)).toBe('#VALUE!')
    expect(result('{TRUE,"4",FALSE},{2,3,4}')).toBe(0)
    expect(result('{TRUE,2,"4",0},{4,3,5,7}')).toBe(result('{2,0},{3,7}'))
    expect(result('{1,#REF!},{2,3}')).toBe('#REF!')
    expect(result('{1,2},{3,#DIV/0!}')).toBe('#DIV/0!')
    expect(result('A1:A2,B1:B2')).toBe(0)
  }
})

it('N05 updates paired sums without shifting unmatched positions [cap:FN-SUMX2MY2] [cap:FN-SUMX2PY2] [cap:FN-SUMXMY2]', () => {
  const cells = worked({ A1: 3, A2: 'x', A4: 2, B1: 4, B2: 9, B3: 0, C1: '=SUMX2MY2(A:A,B:B)', C2: '=SUMX2PY2(A:A,B:B)', C3: '=SUMXMY2(A:A,B:B)' })
  const row = () => cells.values('C1', 'C2', 'C3')
  expect(row()).toEqual([-7, 25, 1])
  cells.type({ B4: -2 })
  expect(row()).toEqual([-7, 33, 17])
  cells.type({ A3: 5 })
  expect(row()).toEqual([18, 58, 42])
  cells.type({ A2: '=1/0' })
  expect(row()).toEqual(['#DIV/0!', '#DIV/0!', '#DIV/0!'])
  cells.type({ A2: undefined, B4: true })
  expect(row()).toEqual([18, 50, 26])
})
