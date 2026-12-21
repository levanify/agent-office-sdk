import { expect, it } from 'vitest'
import { worked, WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { faultsIn, formulaAt, opened, valueAt, written } from './made-file.ts'

it('N05 keeps formulas editable through two XLSX saves [cap:FN-DATEDIF] [cap:FN-XIRR] [cap:FN-IRR] [cap:FN-TREND] [cap:FN-CONCAT] [cap:FN-DGET] [cap:SH-42]', () => {
  for (const date1904 of [false, true]) {
    const first = worked(
      {
        A1: 2023,
        B1: '=DATEDIF(DATE(2011,6,29),DATE(A1,3,1),"YD")',
        A2: 110,
        B2: '=ROUND(XIRR(C1:C3,D1:D3),6)',
        C1: 0,
        C2: -100,
        C3: '=A2',
        D1: 40000,
        D2: 40100,
        D3: 40465,
        A3: 2,
        B3: '=INDEX(TREND({1,4,9,16,25,36,49,64,81,100},,A3),1)',
        A4: 32766,
        B4: '=LEN(CONCAT(REPT("x",A4),"y"))',
        F1: 'Team',
        F2: 'Red',
        F3: 'Green',
        F4: 'Blue',
        G1: 'Score',
        G2: 6,
        G3: 7,
        G4: 8,
        H1: 'Keep',
        H2: '=G1<$A$5',
        A5: 7,
        B5: '=DGET(F1:G4,1,H1:H2)',
        B6: '=ROUND(IRR(C2:C3),6)',
      },
      { calculation: { date1904 } },
    )
    const addresses = ['B1', 'B2', 'B3', 'B4', 'B5', 'B6']
    const expressions = addresses.map((address) => formulaAt(first.book, address))
    expect(expressions).not.toContain(undefined)
    expect(expressions[3]).toBe('LEN(_xlfn.CONCAT(REPT("x",A4),"y"))')
    const roundTrip = (input: WorkedWorkbook) => {
      const { bytes } = written(input.book)
      expect(faultsIn(bytes)).toEqual([])
      const next = opened(bytes)
      expect(next.calculation.date1904).toBe(date1904)
      expect(addresses.map((address) => formulaAt(next, address))).toEqual(expressions)
      expect(addresses.map((address) => valueAt(next, address))).toEqual(
        addresses.map((address) => valueAt(input.book, address)),
      )
      return new WorkedWorkbook(next)
    }
    const second = roundTrip(first)
    expect(second.values(...addresses)).toEqual([245, 0.1, 0, 32767, 'Green', 0.1])
    second.type({ A1: 2024, A2: 90, A3: 4, A4: 32767, A5: 8 })
    expect(second.values(...addresses)).toEqual([246, -0.1, 22, '#VALUE!', '#NUM!', -0.1])
    const third = roundTrip(second)
    expect(third.values(...addresses)).toEqual(second.values(...addresses))
    third.type({ A5: 7, A4: 1 })
    expect(third.values('B4', 'B5')).toEqual([2, 'Green'])
  }
})
