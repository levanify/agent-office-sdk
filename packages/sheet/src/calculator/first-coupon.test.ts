import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 measures February settlement inside the first stub of a long coupon [cap:FN-ODDFPRICE]', () => {
  const book = worked({
    A1: '=ODDFPRICE(DATE(2019,2,28),DATE(2022,9,15),DATE(2019,1,1),DATE(2019,9,15),0.15,0.06,100,2,0)',
    A2: '=ODDFPRICE(DATE(2019,2,28),DATE(2022,9,15),DATE(2019,1,1),DATE(2019,9,15),0.15,0.06,100,4,0)',
  })
  expect(book.value('A1')).toBeCloseTo(128.28951965125094, 10)
  expect(book.value('A2')).toBeCloseTo(128.4175376754169, 10)
})
