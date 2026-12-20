import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 checks power series boundaries [cap:FN-SERIESSUM]', () => {
  const result = (args: string) => resultOfFormula('SERIESSUM(' + args + ')')
  for (const args of ['', '1,1,1', '1,1,1,1,1', '"x",1,1,1', '1,"y",1,1', '1,1,"z",1', '1,1,1,"text"', '1,1,1,{1,TRUE}']) {
    expect(result(args), args).toBe('#VALUE!')
  }
  expect(result('2,1,1,{1,#REF!}')).toBe('#REF!')
  expect(result('1,1/0,2,1')).toBe('#DIV/0!')
  expect(result('1,2,3,NA()')).toBe('#N/A')
})

it('N05 recalculates spilled series terms on coefficient edits [cap:FN-SERIESSUM]', () => {
  const cells = worked({ A1: 1, A2: 2, A3: 3, B1: 2, B2: -1, C1: '=SERIESSUM(B1:B2,0,1,A1:A3)' })
  const results = () => cells.values('C1', 'C2')
  expect(results()).toEqual([17, 2])
  cells.type({ A2: 0 })
  expect(results()).toEqual([13, 4])
  cells.type({ A3: '=NA()' })
  expect(results()).toEqual(['#N/A', '#N/A'])
  cells.type({ A3: 2, B1: 1 })
  expect(results()).toEqual([3, 3])
})
