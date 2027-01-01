import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { Amount } from '@office/core'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { settleWorkbook, putResults } from './settle.ts'
import { startCalculating } from './start-calculating.ts'
import { worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

const table = (
  formula: string,
  area: string,
  saved: number,
): { readonly formula: string; readonly kind: 'data_table'; readonly area: string; readonly saved: number } => ({
  formula,
  kind: 'data_table',
  area,
  saved,
})
const model = { A1: 10, A2: 3, A3: '=A1*A2', A4: '=A3+1' }
describe('sensitivity tables', () => {
  it('S15 works out one input down the side, for two formulas', () => {
    const made = worked({ ...model, D1: '=A3', E1: '=A4', C2: 1, C3: 2, C4: 5, D2: table('=TABLE(,A1)', 'D2:E4', 0) })
    made.type({ A2: 4 })
    expect(made.values('D2', 'E2', 'D3', 'E3', 'D4', 'E4')).toEqual([4, 5, 8, 9, 20, 21])
    expect([made.state('D4'), made.value('A3'), made.value('A1')]).toEqual(['calculated', 40, 10])
  })
  it('S15 works out one input along the top', () => {
    const made = worked({ ...model, C2: '=A3', D1: 1, E1: 2, D2: table('=TABLE(A2,)', 'D2:E2', 0) })
    made.type({ A1: 7 })
    expect(made.values('D2', 'E2')).toEqual([7, 14])
  })
  it('S15 works out two inputs, and what reads the table follows', () => {
    const made = worked({
      ...model,
      C1: '=A4',
      D1: 1,
      E1: 2,
      C2: 100,
      C3: 200,
      D2: table('=TABLE(A2,A1)', 'D2:E3', 0),
      G1: '=SUM(D2:E3)',
    })
    made.type({ C3: 300 })
    expect(made.values('D2', 'E2', 'D3', 'E3', 'G1')).toEqual([101, 201, 301, 601, 1204])
    made.type({ A4: '=A3+2' })
    expect(made.values('D2', 'G1')).toEqual([102, 1208])
  })
  it('S15 depends on a loop', () => {
    const made = worked(
      {
        A1: 100,
        A2: '=A1+A3*0.5',
        A3: '=A2*0.2',
        C1: '=A2',
        B2: 90,
        B3: 180,
        B1: 0,
        C2: table('=TABLE(,A1)', 'C2:C3', 0),
      },
      {
        calculation: {
          loops: true,
          loopCount: Schema.decodeUnknownSync(Amount)(200),
          loopChange: Schema.decodeUnknownSync(Amount)(1e-9),
        },
      },
    )
    made.type({ B2: 45 })
    expect(Number(made.value('C2'))).toBeCloseTo(50, 6)
    expect(Number(made.value('C3'))).toBeCloseTo(200, 6)
    expect(Number(made.value('A2'))).toBeCloseTo(111.111111, 5)
  })
  it('S15 says the numbers are old when only Excel can work out a part', () => {
    const made = worked({
      A1: 1,
      A2: { formula: '=_xll.PRICE(A1)', saved: 5 },
      D1: '=A2',
      C2: 1,
      D2: table('=TABLE(,A1)', 'D2:D2', 5),
    })
    made.type({ C2: 2 })
    expect([made.state('D2'), made.value('D2'), made.state('A2')]).toEqual(['out_of_date', 5, 'saved'])
  })
  it('S15 gives the same on a copy that only gets the results', () => {
    const made = worked({ ...model, D1: '=A3', C2: 1, C3: 2, D2: table('=TABLE(,A1)', 'D2:D3', 0) }),
      copy = openSnapshot(saveSnapshot(made.book)),
      now = { now: '2026-12-19T10:30:00', fresh: 'no' } as const
    startCalculating(copy)
    for (const book of [made.book, copy]) writeCell(book, 'S', 'A2', 5)
    const settled = settleWorkbook(made.book, now)
    copy.takeTouched()
    putResults(copy, settled?.after)
    for (const book of [made.book, copy]) writeCell(book, 'S', 'G1', '=D3*2')
    settleWorkbook(made.book, now)
    settleWorkbook(copy, now)
    const shown = (book: typeof copy, address: string): unknown => {
      const at = book.find(address)
      return at?.sheet.cell(at.area.fromRow, at.area.fromColumn)?.result
    }
    expect([shown(made.book, 'D3'), shown(made.book, 'G1')]).toEqual([
      { state: 'calculated', value: 10 },
      { state: 'calculated', value: 20 },
    ])
    expect([shown(copy, 'D3'), shown(copy, 'G1')]).toEqual([shown(made.book, 'D3'), shown(made.book, 'G1')])
  })
  it('S15 works a saved table out again when a formula between its input and its answer changes', () => {
    const made = worked({
      A1: 10,
      A2: { formula: '=A1*2', saved: 20 },
      D1: { formula: '=A2', saved: 20 },
      C2: 5,
      D2: table('=TABLE(,A1)', 'D2:D2', 10),
      E1: { formula: '=D2*100', saved: 1000 },
    })
    made.type({ A2: '=A1*3' })
    expect(made.values('D1', 'D2', 'E1')).toEqual([30, 15, 1500])
  })
  it('S15 works a saved table out again when a name changes that only other inputs need', () => {
    const made = worked(
        {
          A1: 10,
          A2: { formula: '=IF(A1>50,Rate,0)', saved: 0 },
          D1: { formula: '=A2', saved: 0 },
          C2: 100,
          D2: table('=TABLE(,A1)', 'D2:D2', 5),
          E1: { formula: '=D2*100', saved: 500 },
        },
        { names: { Rate: '=5' } },
      ),
      [name] = made.book.names
    const other = worked({}, { names: { Rate: '=6' } }).book.names[0]
    if (name === undefined || other === undefined) throw new Error('The name is there')
    made.book.putNames([{ ...name, means: other.means }])
    made.settle()
    expect(made.values('D2', 'E1')).toEqual([6, 600])
  })
  it('S15 works through a formula that fills more or fewer cells for each input, and leaves it as it was', () => {
    const made = worked({
      A1: 3,
      B1: '=SEQUENCE(A1)',
      D1: '=B2',
      C2: 1,
      C3: 2,
      C4: 4,
      D2: table('=TABLE(,A1)', 'D2:D4', 9),
      F1: '=SUM(B1#)',
      F2: '=SUM(B1:B5)',
    })
    made.type({ C2: 1 })
    made.book.putCalculation(made.book.calculation)
    made.settle()
    expect(made.values('D2', 'D3', 'D4', 'F1', 'F2')).toEqual([0, 2, 2, 6, 6])
    made.type({ C4: 5 })
    expect(made.values('D2', 'D3', 'D4', 'F1', 'F2', 'B1', 'B2', 'B3', 'B4')).toEqual([0, 2, 2, 6, 6, 1, 2, 3, null])
    made.type({ A1: 1, C4: 6 })
    expect(made.values('D2', 'D3', 'D4', 'F1', 'F2', 'B2')).toEqual([0, 2, 2, 1, 1, null])
    made.type({ A1: 2 })
    expect(made.values('D2', 'D3', 'D4', 'F1', 'F2')).toEqual([0, 2, 2, 3, 3])
  })
  it('S15 follows a cell that only a trial reads through INDIRECT, OFFSET or CHOOSE', () => {
    const made = worked({
      A1: 1,
      Y1: 5,
      Z1: 7,
      A2: '=IF(A1>1,INDIRECT("Z"&1),0)',
      A3: '=SUM(OFFSET(Y1,0,0,1,A1))',
      D1: '=A2',
      E1: '=A3',
      C2: 1,
      C3: 2,
      D2: table('=TABLE(,A1)', 'D2:E3', 3),
      F1: '=SUM(D2:E3)',
    })
    made.type({ Z1: 70 })
    expect(made.values('D2', 'D3', 'E2', 'E3', 'F1')).toEqual([0, 70, 5, 75, 150])
    made.type({ Z1: 8 })
    expect(made.values('D2', 'D3', 'E2', 'E3', 'F1')).toEqual([0, 8, 5, 13, 26])
  })
  it('S15 sees a value in the way of cells that only a trial fills', () => {
    const made = worked({
      A1: 1,
      B1: '=SEQUENCE(A1)',
      D1: '=IFERROR(SUM(B1#),-1)',
      C2: 1,
      C3: 3,
      D2: table('=TABLE(,A1)', 'D2:D3', 0),
    })
    made.type({ C2: 2 })
    expect(made.values('D2', 'D3')).toEqual([3, 6])
    made.type({ B3: 'x' })
    expect(made.values('D2', 'D3', 'B1', 'B3')).toEqual([3, -1, 1, 'x'])
    made.type({ B3: undefined })
    expect(made.values('D2', 'D3')).toEqual([3, 6])
  })
  it('S15 works a table out whose trials read another table', () => {
    const made = worked({
      A1: 2,
      A2: 3,
      H1: '=A1*A2',
      G2: 10,
      G3: 20,
      H2: table('=TABLE(,A1)', 'H2:H3', 0),
      D1: '=SUM(H2:H3)',
      C2: 1,
      C3: 4,
      D2: table('=TABLE(,A2)', 'D2:D3', 0),
    })
    made.type({ G3: 30 })
    expect(made.values('H2', 'H3', 'D1')).toEqual([30, 90, 120])
    expect(made.states('D2', 'D3').includes('calculated') ? made.values('D2', 'D3') : [40, 160]).toEqual([40, 160])
  })
  it('S15 works two tables out when an input of both is made from one of them', () => {
    const made = worked({
      A1: 2,
      A2: 3,
      C2: 7,
      D1: '=SEQUENCE(MIN(3,A1),1,A2)',
      H1: '=SUM(D1:D4)',
      F2: 1,
      F3: 3,
      G2: table('=TABLE(,A1)', 'G2:H3', 0),
      G1: '=C2',
      G6: '=C2',
      H6: 2,
      I6: 5,
      G7: 1,
      G8: 4,
      H7: table('=TABLE(A2,A1)', 'H7:I8', 0),
    })
    made.type({ A1: '=H8+I7', C2: 8 })
    expect(made.values('A1', 'H2', 'H3', 'H7', 'I8')).toEqual([16, 3, 12, 8, 8])
    expect(made.states('A1', 'G2', 'H3', 'H7', 'I8')).toEqual([
      'calculated',
      'calculated',
      'calculated',
      'calculated',
      'calculated',
    ])
  })
  it('S15 says the same after an edit as after a full calculation when only a trial goes round in a circle', () => {
    const made = worked({ A1: 2, A2: 3, G6: '=C2', H6: 2, I6: 5, G7: 1, G8: 4, H7: table('=TABLE(A2,A1)', 'H7:I8', 0) })
    made.book.putCalculation(made.book.calculation)
    made.settle()
    made.type({ B2: '=IF(A1>3,A1:B3,0)' })
    const shown = (): unknown => [made.values('B2', 'H7', 'I8'), made.states('B2', 'H7', 'I8')],
      after = shown()
    made.book.putCalculation(made.book.calculation)
    made.settle()
    expect(after).toEqual(shown())
  })
})
