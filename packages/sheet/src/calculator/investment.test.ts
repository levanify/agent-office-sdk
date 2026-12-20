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

it('N05 prices the published short first coupon and recovers the quoted yield', () => {
  const book = worked({
    A1: '=DATE(2008,11,11)', A2: '=DATE(2021,3,1)', A3: '=DATE(2008,10,15)', A4: '=DATE(2009,3,1)',
    B1: '=ODDFPRICE(A1,A2,A3,A4,0.0785,0.0625,100,2,1)', B2: '=ODDFYIELD(A1,A2,A3,A4,0.0575,84.5,100,2,0)',
    C1: '=ODDFYIELD(A1,A2,A3,A4,0.0785,B1,100,2,1)', C2: '=ODDFPRICE(A1,A2,A3,A4,0.0575,B2,100,2,0)',
  })
  expect(book.value('B1')).toBeCloseTo(113.60, 2)
  expect(book.value('B2')).toBeCloseTo(0.0772, 4)
  expect(book.value('C1')).toBeCloseTo(0.0625, 10)
  expect(book.value('C2')).toBeCloseTo(84.5, 9)
})
it('N05 values a long first or last coupon and rejects dates outside the schedule', () => {
  for (const basis of [0, 1, 2, 3, 4]) {
    const book = worked({
      A1: '=DATE(2023,5,1)', A2: '=DATE(2025,9,1)', A3: '=DATE(2023,3,1)', A4: '=DATE(2024,3,1)', A5: basis,
      B1: '=ODDFPRICE(A1,A2,A3,A4,0.05,0.03,100,2,A5)', B2: '=ODDFYIELD(A1,A2,A3,A4,0.05,B1,100,2,A5)',
      C1: '=ODDLPRICE(A1,A4,A3,0.06,0.04,100,2,A5)', C2: '=ODDLYIELD(A1,A4,A3,0.06,C1,100,2,A5)',
      D1: '=ODDFPRICE(A1,A2,A3,A4+1,0.05,0.03,100,2,A5)', D2: '=ODDLPRICE(A1,A2,A4,0.05,0.03,100,2,A5)',
      E1: '=AMORDEGRC(100,A1,A4,10,0,0.23)', E2: '=AMORLINC(100,A4,A1,10,1,0.1)',
    })
    expect(book.value('B2')).toBeCloseTo(0.03, 10)
    expect(book.value('C2')).toBeCloseTo(0.04, 10)
    expect(book.values('D1', 'D2', 'E1', 'E2')).toEqual(['#NUM!', '#NUM!', '#NUM!', '#NUM!'])
  }
})
