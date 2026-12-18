import { describe, expect, it } from 'vitest'
import { Amount } from '@office/core'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { settleWorkbook, putResults } from './settle.ts'
import { startCalculating } from './calculate.ts'
import { worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

const table = (formula: string, area: string, saved: number): { readonly formula: string; readonly kind: 'data_table'; readonly area: string; readonly saved: number } => ({ formula, kind: 'data_table', area, saved })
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
    const made = worked({ ...model, C1: '=A4', D1: 1, E1: 2, C2: 100, C3: 200, D2: table('=TABLE(A2,A1)', 'D2:E3', 0), G1: '=SUM(D2:E3)' })
    made.type({ C3: 300 })
    expect(made.values('D2', 'E2', 'D3', 'E3', 'G1')).toEqual([101, 201, 301, 601, 1204])
    made.type({ A4: '=A3+2' })
    expect(made.values('D2', 'G1')).toEqual([102, 1208])
  })
  it('S15 depends on a loop', () => {
    const made = worked({ A1: 100, A2: '=A1+A3*0.5', A3: '=A2*0.2', C1: '=A2', B2: 90, B3: 180, B1: 0, C2: table('=TABLE(,A1)', 'C2:C3', 0) }, { calculation: { loops: true, loopCount: Amount.parse(200), loopChange: Amount.parse(1e-9) } })
    made.type({ B2: 45 })
    expect(Number(made.value('C2'))).toBeCloseTo(50, 6)
    expect(Number(made.value('C3'))).toBeCloseTo(200, 6)
    expect(Number(made.value('A2'))).toBeCloseTo(111.111111, 5)
  })
  it('S15 says the numbers are old when only Excel can work out a part', () => {
    const made = worked({ A1: 1, A2: { formula: '=_xll.PRICE(A1)', saved: 5 }, D1: '=A2', C2: 1, D2: table('=TABLE(,A1)', 'D2:D2', 5) })
    made.type({ C2: 2 })
    expect([made.state('D2'), made.value('D2'), made.state('A2')]).toEqual(['out_of_date', 5, 'saved'])
  })
  it('S15 gives the same on a copy that only gets the results', () => {
    const made = worked({ ...model, D1: '=A3', C2: 1, C3: 2, D2: table('=TABLE(,A1)', 'D2:D3', 0) }), copy = openSnapshot(saveSnapshot(made.book)), now = { now: '2026-12-19T10:30:00', fresh: 'no' } as const
    startCalculating(copy)
    for (const book of [made.book, copy]) writeCell(book, 'S', 'A2', 5)
    const settled = settleWorkbook(made.book, now)
    copy.takeTouched()
    putResults(copy, settled?.after)
    for (const book of [made.book, copy]) writeCell(book, 'S', 'G1', '=D3*2')
    settleWorkbook(made.book, now)
    settleWorkbook(copy, now)
    const shown = (book: typeof copy, address: string): unknown => { const at = book.find(address); return at?.sheet.cell(at.area.fromRow, at.area.fromColumn)?.result }
    expect([shown(made.book, 'D3'), shown(made.book, 'G1')]).toEqual([{ state: 'calculated', value: 10 }, { state: 'calculated', value: 20 }])
    expect([shown(copy, 'D3'), shown(copy, 'G1')]).toEqual([shown(made.book, 'D3'), shown(made.book, 'G1')])
  })
})
