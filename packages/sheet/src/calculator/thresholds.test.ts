import { expect, it } from 'vitest'
import { thresholdExamples } from './threshold-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 returns a numeric indicator for matching values [cap:FN-DELTA]', () => {
  for (const [formula, answer] of thresholdExamples.DELTA) expect(resultOfFormula(formula), formula).toBe(answer)
})

it('N05 includes equality at the threshold [cap:FN-GESTEP]', () => {
  for (const [formula, answer] of thresholdExamples.GESTEP) expect(resultOfFormula(formula), formula).toBe(answer)
})

it('N05 checks comparison argument boundaries [cap:FN-DELTA] [cap:FN-GESTEP]', () => {
  for (const name of ['DELTA', 'GESTEP']) {
    const result = (args: string) => resultOfFormula(name + '(' + args + ')')
    for (const args of ['', '1,2,3', '"x"', '1,"bad"']) expect(result(args)).toBe('#VALUE!')
    expect(result('A1')).toBe(1)
    expect(result('0,')).toBe(1)
    expect(result('"2",2')).toBe(1)
    expect(result('TRUE,1')).toBe(1)
    expect(result('FALSE')).toBe(1)
    expect(result('NA()')).toBe('#N/A')
    expect(result('2,1/0')).toBe('#DIV/0!')
  }
})

it('N12 recalculates numeric indicators and totals after threshold edits [cap:FN-DELTA] [cap:FN-GESTEP]', () => {
  const cells = worked({ A1: 0, B1: '=DELTA({-1,0,1},A1)', B2: '=GESTEP({-1,0,1},A1)', E1: '=SUM(B1#)', E2: '=SUM(B2#)' })
  const read = () => cells.values('B1', 'C1', 'D1', 'E1', 'B2', 'C2', 'D2', 'E2')
  expect(read()).toEqual([0, 1, 0, 1, 0, 1, 1, 2])
  cells.type({ A1: -1 })
  expect(read()).toEqual([1, 0, 0, 1, 1, 1, 1, 3])
})
