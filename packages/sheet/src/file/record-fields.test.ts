import { expect, it } from 'vitest'
import { worked, WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { faultsIn, formulaAt, opened, valueAt, written } from './made-file.ts'

it('N05 resolves DGET fields per record and preserves standalone criteria on XLSX reopen [cap:FN-DGET]', () => {
  const first = worked({
    A1: 'Team',
    B1: 'Age',
    C1: 'Size',
    D1: 'Active',
    A2: 'Red',
    B2: 6,
    C2: 45,
    D2: false,
    A3: 'Blue',
    B3: 7,
    C3: 'unknown',
    D3: true,
    A4: 'Green',
    B4: 9,
    C4: 70,
    D4: false,
    F1: 'Formula',
    F2: '=active=TRUE',
    G2: '=AGE<7',
    H1: 'Formula',
    H2: '=Size/7=10',
    I1: '=DGET(A1:D4,1,F1:F2)',
    I2: '=DGET(A1:D4,1,G1:G2)',
    I3: '=DGET(A1:D4,1,H1:H2)',
    J2: 3,
    J3: 7,
    J4: 1,
  })
  const outputs = ['I1', 'I2', 'I3']
  const criteria = ['F2', 'G2', 'H2']
  const reload = (before: WorkedWorkbook) => {
    const { bytes } = written(before.book)
    expect(faultsIn(bytes)).toEqual([])
    const book = opened(bytes)
    for (const cell of [...criteria, ...outputs]) {
      expect(formulaAt(book, cell)).toBe(formulaAt(before.book, cell))
      expect(valueAt(book, cell)).toEqual(valueAt(before.book, cell))
    }
    return new WorkedWorkbook(book)
  }
  expect(first.values(...criteria)).toEqual(['#NAME?', '#NAME?', '#NAME?'])
  expect(first.values(...outputs)).toEqual(['Blue', 'Red', 'Green'])
  const next = reload(first)
  next.type({ F2: '=age=J2', G2: '=age+size=79', H2: '=Size/7=10' })
  expect(next.values(...outputs)).toEqual(['Blue', 'Green', 'Green'])
  next.type({ J3: 0, J4: 9, C2: 70 })
  expect(next.values(...outputs)).toEqual(['Green', 'Green', '#NUM!'])
  const last = reload(next)
  last.type({ C1: 'age' })
  expect(last.values(...outputs)).toEqual(['#VALUE!', '#VALUE!', '#VALUE!'])
  last.type({ C1: 'Size', H2: '=#NAME?/7=10', C2: 45 })
  expect(last.values(...outputs)).toEqual(['Green', 'Green', '#VALUE!'])
  last.type({ G2: '=absent<7', F2: '=age<7', F1: 'Age' })
  expect(last.values(...outputs)).toEqual(['#VALUE!', '#VALUE!', '#VALUE!'])
  const named = worked({ A1: 'Age', A2: 6, A3: 7, B2: '=age<7', C1: '=DGET(A1:A3,1,B1:B2)' }, { names: { age: '=8' } })
  expect(named.values('B2', 'C1')).toEqual([false, '#VALUE!'])
})
