import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 switches bill yield conventions after 182 days and admits a leap year [cap:FN-TBILLEQ]', () => {
  const book = worked({
    A1: '=DATE(2023,9,1)', A2: '=DATE(2023,1,1)',
    B1: '=TBILLEQ(A1,A1+182,0.05)', B2: '=TBILLEQ(A1,A1+183,0.05)', B3: '=TBILLEQ(A1,A1+365,0.05)', B4: '=TBILLEQ(A1,A1+366,0.05)',
    C1: '=TBILLEQ(A1,A1+367,0.05)', C2: '=TBILLEQ(A2,A2+366,0.05)', C3: '=TBILLEQ(A1,A1+200,1.8)', C4: '=TBILLEQ(A1,A1+183,0)',
  })
  expect(book.value('B1')).toBeCloseTo(0.052009119407238534, 12)
  expect(book.value('B2')).toBeCloseTo(0.0520128354682795, 12)
  expect(book.value('B3')).toBeCloseTo(0.05270709977197674, 12)
  expect(book.value('B4')).toBeCloseTo(0.05285727770682813, 12)
  expect(book.values('C1', 'C2', 'C3', 'C4')).toEqual(Array(4).fill('#NUM!'))
})

it('N05 discounts all maturity cash flows on one time basis [cap:FN-PRICEMAT]', () => {
  const book = worked({
    A1: '=PRICEMAT(DATE(2015,3,1),DATE(2016,9,1),DATE(2015,1,1),0.04,0.06,1)',
    A2: '=PRICEMAT(DATE(2023,3,31),DATE(2024,10,1),DATE(2023,1,1),0.07,0.06,0)',
    A3: '=PRICEMAT(DATE(2020,3,29),DATE(2021,9,29),DATE(2020,1,1),0.19,0.06,1)',
  })
  expect(book.value('A1')).toBeCloseTo(97.18257038617746, 10)
  expect(book.value('A2')).toBeCloseTo(101.23165137614679, 10)
  expect(book.value('A3')).toBeCloseTo(117.51270867799667, 10)
})

it('N05 annualizes maturity yields across leap and US month ends [cap:FN-YIELDMAT]', () => {
  const book = worked({
    A1: '=YIELDMAT(DATE(2015,3,1),DATE(2016,9,1),DATE(2015,1,1),0.04,101,1)',
    A2: '=YIELDMAT(DATE(2023,3,31),DATE(2024,10,1),DATE(2023,1,1),0.07,101,0)',
  })
  expect(book.value('A1')).toBeCloseTo(0.032823178007943897, 12)
  expect(book.value('A2')).toBeCloseTo(0.06163828061638278, 12)
})

it('N05 discounts the first payment independently from its coupon amount [cap:FN-ODDFPRICE]', () => {
  const book = worked({
    A1: '=ODDFPRICE(DATE(2017,3,15),DATE(2020,9,15),DATE(2017,1,1),DATE(2017,9,15),0.1,0.06,100,2,2)',
    A2: '=ODDFPRICE(DATE(2019,3,28),DATE(2022,9,15),DATE(2019,1,1),DATE(2019,9,15),0.15,0.06,100,4,2)',
    A3: '=ODDFPRICE(DATE(2023,3,31),DATE(2026,9,15),DATE(2023,1,1),DATE(2023,9,15),0.07,0.06,100,4,0)',
  })
  expect(book.value('A1')).toBeCloseTo(112.32636482436212, 10)
  expect(book.value('A2')).toBeCloseTo(127.77592442522415, 10)
  expect(book.value('A3')).toBeCloseTo(103.03402228307499, 10)
})

it('N05 solves first coupon yield from an independent clean price [cap:FN-ODDFYIELD]', () => {
  const book = worked({
    A1: '=ODDFYIELD(DATE(2017,3,15),DATE(2020,9,15),DATE(2017,1,1),DATE(2017,9,15),0.1,88,100,2,2)',
    A2: '=ODDFYIELD(DATE(2023,3,31),DATE(2026,9,15),DATE(2023,1,1),DATE(2023,9,15),0.07,88,100,4,0)',
  })
  expect(book.value('A1')).toBeCloseTo(0.14380081718474624, 10)
  expect(book.value('A2')).toBeCloseTo(0.11192594722229662, 10)
})

it('N05 keeps the last coupon amount independent of March 31 settlement [cap:FN-ODDLPRICE]', () => {
  const book = worked({ A1: '=ODDLPRICE(DATE(2023,3,31),DATE(2023,9,15),DATE(2023,1,15),0.07,0.06,100,4,0)' })
  expect(book.value('A1')).toBeCloseTo(100.38759124087591, 10)
})

it('N05 uses the full last coupon in the March 31 yield [cap:FN-ODDLYIELD]', () => {
  const book = worked({ A1: '=ODDLYIELD(DATE(2023,3,31),DATE(2023,9,15),DATE(2023,1,15),0.07,99,100,4,0)' })
  expect(book.value('A1')).toBeCloseTo(0.09095935580509301, 10)
})
