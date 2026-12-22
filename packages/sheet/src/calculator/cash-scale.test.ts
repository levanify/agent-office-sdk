import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 keeps periodic returns and real-root checks independent of the cash unit [cap:SH-42] [cap:FN-IRR]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      { A1: -100, A2: 90, A3: 90, B1: '=IRR(A1:A3)', B2: '=IRR(A1:A3,0.15)' },
      { calculation: { date1904 } },
    )
    for (const scale of [1, 1e306, -1e306, 1e-20]) {
      book.type({ A1: -100 * scale, A2: 90 * scale, A3: 90 * scale })
      for (const result of book.values('B1', 'B2')) expect(result).toBeCloseTo(0.5, 10)
      book.type({ A2: 30 * scale, A3: 10 * scale })
      for (const result of book.values('B1', 'B2')) {
        expect(result).not.toBe('#NUM!')
        expect(result).toBeCloseTo(-0.5, 10)
      }
      book.type({ A2: 90 * scale, A3: -50 * scale })
      expect(book.values('B1', 'B2')).toEqual(['#NUM!', '#NUM!'])
    }
  }
})

it('N05 preserves payable instalments when the total exceeds the numeric range [cap:SH-42] [cap:FN-PMT]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      { A1: 1e308, B1: '=PMT(0,4,A1,A1)', B2: '=PMT(2,2,A1,0,1)', B3: '=PMT(2,2,A1,0,0)', B4: '=PMT(0,4,A1,-A1)' },
      { calculation: { date1904 } },
    )
    expect(book.values('B1', 'B2', 'B3')).toEqual([-5e307, -7.5e307, '#NUM!'])
    expect(book.value('B4')).toBeCloseTo(0, 12)
    book.type({ A1: -1e308 })
    expect(book.values('B1', 'B2', 'B3')).toEqual([5e307, 7.5e307, '#NUM!'])
    expect(book.value('B4')).toBeCloseTo(0, 12)
    book.type({ A1: 100 })
    expect(book.values('B1', 'B2', 'B3')).toEqual([-50, -75, -225])
    expect(book.value('B4')).toBeCloseTo(0, 12)
  }
})

it('N05 discounts an immediate payment only for later instalments [cap:SH-42] [cap:FN-PV]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      { A1: -1e308, B1: '=PV(1,1,A1,0,1)', B2: '=PV(1,1,A1,0,0)', B3: '=PV(1,2,A1,0,1)', B4: '=PV(0,2,A1)' },
      { calculation: { date1904 } },
    )
    expect(book.values('B1', 'B2', 'B3', 'B4')).toEqual([1e308, 5e307, 1.5e308, '#NUM!'])
    book.type({ A1: 1e308 })
    expect(book.values('B1', 'B2', 'B3', 'B4')).toEqual([-1e308, -5e307, -1.5e308, '#NUM!'])
    book.type({ A1: -100 })
    expect(book.values('B1', 'B2', 'B3', 'B4')).toEqual([100, 50, 150, 200])
  }
})

it('N05 finds steep negative periodic returns and follows the guess for multiple solutions [cap:SH-42] [cap:FN-IRR]', () => {
  const book = worked({ A1: -100, A2: 1, A3: 1, A4: 1, B1: '=IRR(A1:A4)', B2: '=IRR(A1:A4,0.2)' })
  for (const rate of book.values('B1', 'B2')) {
    expect(rate).not.toBe('#NUM!')
    expect(rate).toBeLessThan(0)
    expect(rate).toBeGreaterThan(-1)
    const growth = 1 + Number(rate)
    expect(100 * growth ** 3 - growth ** 2 - growth - 1).toBeCloseTo(0, 10)
  }
  book.type({ A2: 230, A3: -132, A4: 0 })
  expect(book.value('B1')).toBeCloseTo(0.1, 10)
  expect(book.value('B2')).toBeCloseTo(0.2, 10)
})

it('N05 refuses a false XIRR bracket where discounted annual amounts overflow [cap:SH-42] [cap:FN-XIRR]', () => {
  for (const date1904 of [false, true]) {
    const book = worked(
      { A1: -100, A2: 90, A3: -200, B1: 40000, B2: 40365, B3: 40730, C1: '=XIRR(A1:A3,B1:B3)', C2: '=IRR(A1:A3)' },
      { calculation: { date1904 } },
    )
    for (const scale of [1, 1e305, -1e305]) {
      book.type({ A1: -100 * scale, A2: 90 * scale, A3: -200 * scale })
      expect(book.values('C1', 'C2')).toEqual(['#NUM!', '#NUM!'])
      book.type({ A3: 90 * scale })
      expect(book.value('C1')).toBeCloseTo(0.5, 7)
      expect(book.value('C2')).toBeCloseTo(0.5, 10)
    }
  }
})

it('N05 keeps the two-payment return when the final period pays nothing [cap:SH-42] [cap:FN-IRR]', () => {
  const book = worked({ A1: -100, A2: 1, A3: 0, B1: '=IRR(A1:A3)', B2: '=IRR(A1:A3,0.15)' })
  for (const scale of [1, 1e306, -1e306, 1e-20]) {
    book.type({ A1: -100 * scale, A2: scale })
    for (const result of book.values('B1', 'B2')) {
      expect(result).not.toBe('#NUM!')
      expect(result).toBeCloseTo(-0.99, 12)
    }
  }
})
