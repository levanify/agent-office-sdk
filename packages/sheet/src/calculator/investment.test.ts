import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 rejects bad fraction units and compounds only numeric rates or empty cells', () => {
  const book = worked({ A1: 0.1, A3: -0.2, A4: 'x', B1: '=FVSCHEDULE(100,A1:A3)', B2: '=FVSCHEDULE(100,A1:A4)', B3: '=DOLLARDE(1.25,0)', B4: '=DOLLARFR(2.5,-1)', B5: '=PDURATION(0,100,200)', B6: '=DOLLARDE(DOLLARFR(-1.125,16.9),16)' })
  expect(book.value('B1')).toBeCloseTo(88, 10)
  expect(book.values('B2', 'B3', 'B4', 'B5', 'B6')).toEqual(['#VALUE!', '#DIV/0!', '#NUM!', '#NUM!', -1.125])
})

it('N05 checks discount and maturity quotes against the inverse yield using each day-count basis', () => {
  for (let basis = 0; basis <= 4; basis++) {
    const book = worked({
      A1: '=DATE(2024,3,15)', A2: '=DATE(2024,9,15)', A3: '=DATE(2024,1,15)', A4: basis,
      B1: '=PRICEDISC(A1,A2,0.09,100,A4)', B2: '=YIELDDISC(A1,A2,B1,100,A4)', B3: '=INTRATE(A1,A2,B1,100,A4)', B4: '=RECEIVED(A1,A2,B1,0.09,A4)',
      C1: '=PRICEMAT(A1,A2,A3,0.08,0.04,A4)', C2: '=YIELDMAT(A1,A2,A3,0.08,C1,A4)', C3: '=ACCRINTM(A1,A1,0.05)', C4: '=COUPDAYSNC(A1,A2,3,A4)',
      D1: '=TBILLEQ(A1,A1,0.1)', D2: '=INTRATE(A2,A1,10,11)', D3: '=RECEIVED(A1,A2,100,0.1,5)', D4: '=YIELDDISC(A1,A2,0,100,A4)',
    })
    expect(book.value('B2')).toBeCloseTo(Number(book.value('B3')), 10)
    expect(book.value('B4')).toBeCloseTo(100, 10)
    expect(book.value('C2')).toBeCloseTo(0.04, 10)
    expect(book.values('C3', 'C4', 'D1', 'D2', 'D3', 'D4')).toEqual(Array(6).fill('#NUM!'))
  }
})
