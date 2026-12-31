import { Schema } from 'effect'
import { Amount } from '@office/core'
import { describe, expect, it } from 'vitest'
import { worked, type WorkedWorkbook } from './worked-workbook.ts'
import type { WrittenCell } from './written-workbook.ts'

const amount = (n: number) => Schema.decodeUnknownSync(Amount)(n),
  numbers = { A1: 'Sum', A2: 1, A3: 2, A4: 4, A5: 8, A6: 16 }
function hide(
  made: WorkedWorkbook,
  rows: readonly number[],
  why: 'by hand' | 'by a filter' | 'shown again' = 'by hand',
): void {
  for (const row of rows) {
    const found = made.book.find(`S!A${row}`)
    if (found !== undefined)
      made.book.putRowSize(found.sheet.id, found.area.fromRow, {
        hidden: why !== 'shown again',
        ...(why === 'by a filter' ? { filtered: true } : {}),
        level: amount(0),
        folded: false,
      })
  }
}

describe('totals and hidden rows', () => {
  it('N05 counts rows hidden by hand in SUBTOTAL 1 to 11, and not in 101 to 111', () => {
    const made = worked({
      ...numbers,
      C1: '=SUBTOTAL(9,A2:A6)',
      C2: '=SUBTOTAL(109,A2:A6)',
      C3: '=SUBTOTAL(2,A:A)',
      C4: '=SUBTOTAL(102,A:A)',
      C5: '=SUM(A2:A6)',
    })
    expect(made.values('C1', 'C2', 'C3', 'C4', 'C5')).toEqual([31, 31, 5, 5, 31])
    hide(made, [3, 5])
    made.settle()
    expect(made.values('C1', 'C2', 'C3', 'C4', 'C5')).toEqual([31, 21, 5, 3, 31])
    hide(made, [3], 'shown again')
    made.settle()
    expect(made.values('C1', 'C2', 'C3', 'C4', 'C5')).toEqual([31, 23, 5, 4, 31])
  })
  it('N05 leaves rows that a filter hides out of every SUBTOTAL, and takes them back', () => {
    const made = worked({ ...numbers, C1: '=SUBTOTAL(9,A2:A6)', C2: '=SUBTOTAL(104,A2:A6)', D1: '=C1*10' })
    hide(made, [5, 6], 'by a filter')
    made.settle()
    expect(made.values('C1', 'C2', 'D1')).toEqual([7, 4, 70])
    hide(made, [5, 6], 'shown again')
    made.settle()
    expect(made.values('C1', 'C2', 'D1')).toEqual([31, 16, 310])
  })
  it('N05 counts a row hidden by hand inside a filtered area in SUBTOTAL 1 to 11', () => {
    const made = worked({ ...numbers, C1: '=SUBTOTAL(9,A2:A6)', C2: '=SUBTOTAL(109,A2:A6)' })
    hide(made, [6], 'by a filter')
    hide(made, [3])
    made.settle()
    expect(made.values('C1', 'C2')).toEqual([15, 13])
    hide(made, [6])
    made.settle()
    expect(made.values('C1', 'C2')).toEqual([31, 13])
  })
  it('N05 counts no total twice', () => {
    const made = worked({
      A1: 1,
      A2: 2,
      A3: '=SUBTOTAL(9,A1:A2)',
      A4: 5,
      A5: '=1+SUBTOTAL(9,A4)',
      A6: '=SUM(A1:A2)',
      A7: '=SUBTOTAL(9,A1:A6)',
      A8: '=AGGREGATE(9,3,A1:A7)',
      A9: '=AGGREGATE(9,4,A1:A2,A7)',
    })
    expect(made.values('A3', 'A5', 'A7', 'A8', 'A9')).toEqual([3, 6, 11, 11, 14])
  })
  it('N05 leaves hidden rows and errors out of AGGREGATE, as its option says', () => {
    const made = worked({
      ...numbers,
      A4: '=1/0',
      C1: '=AGGREGATE(9,5,A2:A6)',
      C2: '=AGGREGATE(9,6,A2:A6)',
      C3: '=AGGREGATE(9,7,A2:A6)',
      C4: '=AGGREGATE(14,7,A2:A6,1)',
      C5: '=AGGREGATE(9,3,A2:A6)',
    })
    hide(made, [6])
    made.settle()
    expect(made.values('C1', 'C2', 'C3', 'C4', 'C5')).toEqual(['#DIV/0!', 27, 11, 8, 11])
  })
  it('N05 counts 20,000 formulas and follows a change above them', () => {
    const rows = Array.from({ length: 20_000 }, (_, i) => i + 1),
      made = worked({
        ...Object.fromEntries(
          rows.flatMap((r): [string, WrittenCell][] => [
            [`A${r}`, r],
            [`B${r}`, `=A${r}*2`],
          ]),
        ),
        D1: '=SUBTOTAL(9,B1:B20000)',
        D2: '=SUBTOTAL(109,B:B)',
      })
    made.type({ A1: 2 })
    expect(made.values('D1', 'D2')).toEqual([400_020_002, 400_020_002])
  })
})
describe('functions that fill several cells', () => {
  const cells = { A1: 'fruit', B1: 'kg', A2: 'pear', B2: 3, A3: 'Apple', B3: 5, A4: 'fig', B4: 1, A5: 'apple', B5: 2 }
  it('N05 fills a block with FILTER, SORT and UNIQUE, and moves with the cells', () => {
    const made = worked({
      ...cells,
      D1: '=FILTER(A2:B5,B2:B5>1)',
      G1: '=SORT(A2:B5,2,-1)',
      J1: '=UNIQUE(A2:A5)',
      L1: '=SORT(UNIQUE(FILTER(A:A,B:B>1)))',
    })
    expect(made.values('D1', 'E1', 'D3', 'E3', 'D4')).toEqual(['pear', 3, 'apple', 2, null])
    expect(made.values('G1', 'H1', 'G4', 'H4')).toEqual(['Apple', 5, 'fig', 1])
    expect(made.values('J1', 'J2', 'J3', 'J4')).toEqual(['pear', 'Apple', 'fig', null])
    expect(made.values('L1', 'L2', 'L3', 'L4')).toEqual(['Apple', 'fruit', 'pear', null])
    made.type({ B4: 9 })
    expect(made.values('D3', 'E3', 'D4', 'E4', 'G1', 'H1')).toEqual(['fig', 9, 'apple', 2, 'fig', 9])
  })
  it('N05 fills a row with XLOOKUP, and one value for each when it looks for several', () => {
    const made = worked({
      ...cells,
      D1: '=XLOOKUP("fig",A2:A5,A2:B5)',
      D3: '=XLOOKUP({"fig";"pear"},A2:A5,B2:B5)',
      F1: '=SUM(XLOOKUP("pear",A2:A5,B2:B5):XLOOKUP("fig",A2:A5,B2:B5))',
    })
    expect(made.values('D1', 'E1', 'D3', 'D4', 'F1')).toEqual(['fig', 1, 1, 3, 9])
  })
  it('N05 follows INDIRECT to another sheet, a name, a table of cells and a moved address', () => {
    const made = worked(
      {
        A1: 'A3',
        A3: 5,
        A4: 6,
        B1: '=INDIRECT(A1)',
        B2: '=SUM(INDIRECT("kilos"))',
        B3: '=SUM(INDIRECT("A"&3&":A"&4))',
      },
      { names: { kilos: 'S!$A$3:$A$4' } },
    )
    expect(made.values('B1', 'B2', 'B3')).toEqual([5, 11, 11])
    made.type({ A1: 'A4', A3: 10 })
    expect(made.values('B1', 'B2', 'B3')).toEqual([6, 16, 16])
  })
})
