import { expect, it } from 'vitest'
import { Amount } from '@office/core'
import { worked } from './worked-workbook.ts'

const loops = { calculation: { loops: true, loopCount: Amount.parse(100), loopChange: Amount.parse(1e-9) } }
it('N05 follows a whole list when it grows, shrinks and becomes one value [cap:SH-34]', () => {
  const book = worked({ A1: 3, B1: '=SEQUENCE(A1)', D1: '=SUM(B1#*2)', E1: '=B1#+1', F1: '=ROWS(E1#)' })
  expect(book.values('D1', 'F1', 'E3')).toEqual([12, 3, 4])
  book.type({ A1: 5 })
  expect(book.values('D1', 'F1', 'E5')).toEqual([30, 5, 6])
  book.type({ A1: 1 })
  expect(book.values('D1', 'F1', 'E1', 'E2')).toEqual([2, 1, 2, null])
  book.type({ A1: 2 })
  expect(book.values('D1', 'F1', 'E2')).toEqual([6, 2, 3])
})
it('N05 follows a list whose later values change while its first value stays [cap:SH-34]', () => {
  const book = worked({ A1: 1, A2: 2, A3: 3, C1: '=A1:A3*1', D1: '=SUM(C1#)', E1: '=INDEX(C1#,3)' })
  book.type({ A3: 10 })
  expect(book.values('C1', 'D1', 'E1')).toEqual([1, 13, 10])
})
it('N05 says that a whole list is not there when its cells are taken [cap:SH-34]', () => {
  const book = worked({ B1: '=SEQUENCE(3)', B2: 'taken', D1: '=SUM(B1#)', E1: '=F1#', F1: 5 })
  expect(book.values('B1', 'D1', 'E1')).toEqual(['#SPILL!', '#REF!', '#REF!'])
  book.type({ B2: undefined })
  expect(book.values('B1', 'D1')).toEqual([1, 6])
})
it('N16 settles a circle that goes through a list [cap:SH-52]', () => {
  const book = worked({ A1: 100, B1: '=C1:C3*0.5', C1: '=A1+B1', C2: '=A1+B2', C3: '=A1+B3', E1: '=SUM(B1#)' }, loops)
  expect(Number(book.value('E1'))).toBeCloseTo(300, 5)
  book.type({ A1: 200 })
  expect(Number(book.value('E1'))).toBeCloseTo(600, 5)
  expect(Number(book.value('B3'))).toBeCloseTo(200, 5)
})
it('N05 works out rarely used functions inside lists, words and lambdas [cap:FN-MAP] [cap:FN-PMT] [cap:FN-MEDIAN]', () => {
  const book = worked({
    A1: 1,
    A2: 5,
    A3: 9,
    C1: '=SUM(MAP(A1:A3,LAMBDA(n,MEDIAN(n,4,6))))',
    C2: '=LET(rate,0.05,ROUND(SUM(PMT(rate,{10;20},100)),4))',
    C3: '=SUM(MMULT({1,2;3,4},{1;1}))',
    C4: '=CONCAT(MAP({"ab cd";"ef"},PROPER))',
    C5: '=MATCH("g*",{"red";"green"},0)',
    C6: '=ISERROR(SEARCH("z",TEXT(A1:A1,"0.00")))',
  })
  expect(book.values('C1', 'C2', 'C3', 'C4', 'C5', 'C6')).toEqual([15, -20.9747, 10, 'Ab CdEf', 2, true])
  book.type({ A3: 5 })
  expect(book.value('C1')).toBe(14)
})
it('N05 writes a list again after its own cells are emptied or moved aside [cap:FN-SEQUENCE]', () => {
  const book = worked({ B1: '=SEQUENCE(3)', D1: '=SUM(B1:B3)', E1: '=B2*10' }),
    own = book.cell('B1')
  expect(own?.formula?.area).toBeDefined()
  book.type({ B2: undefined, B3: undefined })
  expect(book.values('B1', 'B2', 'B3', 'D1', 'E1')).toEqual([1, 2, 3, 6, 20])
  book.type({ B2: 9 })
  expect(book.values('B1', 'B2', 'D1', 'E1')).toEqual(['#SPILL!', 9, '#SPILL!', 90])
})
