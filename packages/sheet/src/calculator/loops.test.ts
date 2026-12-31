import { Schema } from 'effect'
import { Amount } from '@office/core'
import { describe, expect, it } from 'vitest'
import { rowKey } from '../model/ids.ts'
import { RecordedResults, putResults, settleWorkbook } from './settle.ts'
import { worked, WorkedWorkbook } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

const loops = { calculation: { loops: true } }
describe('circular formulas', () => {
  it('N10 starts from the saved results, and leaves a loop that has settled alone', () => {
    const made = new WorkedWorkbook({ sheets: { S: { A1: { formula: '=A1/2+1', saved: 2 } } }, ...loops })
    expect(made.settle()).toEqual([])
    expect(made.value('A1')).toBe(2)
    expect(made.calculator.loops()).toHaveLength(1)
  })
  it('N10 goes round until the change is small enough, or as often as the file allows', () => {
    expect(worked({ A1: '=A1/2+1' }, loops).value('A1')).toBeCloseTo(2, 2)
    expect(worked({ A1: '=A1+1' }, loops).value('A1')).toBe(100)
    expect(
      worked({ A1: '=A1+1' }, { calculation: { loops: true, loopCount: Schema.decodeUnknownSync(Amount)(7) } }).value(
        'A1',
      ),
    ).toBe(7)
  })
  it('N10 goes on from the last results when a new formula closes the loop', () => {
    const made = worked({ A1: 100, B1: '=A1', C1: '=B1' }, loops)
    made.type({ A1: '=IF(C1>50,C1,0)' })
    expect(made.values('A1', 'B1', 'C1')).toEqual([100, 100, 100])
    const valued = worked({ A1: 1000, A2: 200, B1: 0.8, C1: '=1/(0.1*B1+0.02*(1-B1)-0.02)*A1*0.07-A2' }, loops),
      right = valued.value('C1')
    valued.type({ B1: '=C1/(C1+A2)' })
    expect(typeof right === 'number' && right > 0).toBe(true)
    expect(Number(valued.value('C1'))).toBeGreaterThan(0)
    expect(Number(valued.value('B1'))).toBeGreaterThan(0.5)
  })
  it('N10 carries a change through a long chain in a circle in a few rounds', () => {
    const chain = Object.fromEntries(
        Array.from({ length: 200 }, (_, i) => [`B${i + 2}`, `=B${i + 1}*0.99+$A$1+$C$1*0`]),
      ),
      made = worked(
        { A1: 10, B1: 0, ...chain, C1: '=B201*0.0001' },
        { calculation: { loops: true, loopCount: Schema.decodeUnknownSync(Amount)(5) } },
      ),
      end = (input: number): number => input * ((1 - 0.99 ** 200) / 0.01)
    expect(made.value('B201')).toBeCloseTo(end(10), 6)
    made.type({ A1: 20 })
    expect(made.value('B201')).toBeCloseTo(end(20), 6)
    expect(made.calculator.loops()).toHaveLength(201)
  })
  it('N10 keeps the answer it is near when a loop has two', () => {
    const squares = (saved: number) =>
      new WorkedWorkbook({ sheets: { S: { B1: 0, A1: { formula: '=IF(A1>5,10,1)+B1*0', saved } } }, ...loops })
    for (const saved of [10, 1]) {
      const made = squares(saved)
      made.type({ B1: 3 })
      expect(made.value('A1')).toBe(saved)
    }
  })
  it('N10 solves interest on an average balance across several cells, and again after an edit', () => {
    const made = worked({ A1: 1000, B1: 0.1, C1: '=(A1+D1)/2*B1', D1: '=A1+C1' }, loops)
    expect(made.value('D1')).toBeCloseTo((1000 * 1.05) / 0.95, 2)
    made.type({ B1: 0.2 })
    expect(made.value('D1')).toBeCloseTo((1000 * 1.1) / 0.9, 2)
  })
  it('N10 without iteration keeps the last results, marks them when an input changes, and lists the loop', () => {
    const made = worked({
      A1: 5,
      B1: { formula: '=C1+A1', saved: 7 },
      C1: { formula: '=B1-5', saved: 2 },
      D1: { formula: '=B1*2', saved: 14 },
      E1: '=A1*2',
    })
    expect(made.states('B1', 'C1')).toEqual(['saved', 'saved'])
    expect(made.calculator.loops()).toHaveLength(2)
    made.type({ A1: 6 })
    expect(made.states('B1', 'C1', 'D1', 'E1')).toEqual(['out_of_date', 'out_of_date', 'out_of_date', 'calculated'])
    expect(made.values('B1', 'C1', 'D1')).toEqual([7, 2, 14])
  })
  it('N10 shows no number for a new loop without iteration, and the number once the loop is broken', () => {
    const made = worked({ A1: 1, B1: '=A1+1' })
    made.type({ A1: '=B1' })
    expect(made.state('A1')).toBe('missing')
    expect(made.calculator.loops()).toHaveLength(2)
    made.type({ A1: 4 })
    expect([made.value('B1'), made.state('B1'), made.calculator.loops()]).toEqual([5, 'calculated', []])
  })
  it('N10 sees no loop where a formula reads itself only in a branch it does not take', () => {
    const made = worked({ A1: 1, B1: '=IF(A1=1,10,B1)', C1: '=ROW(C1)' })
    expect([made.values('B1', 'C1'), made.calculator.loops()]).toEqual([[10, 1], []])
  })
  it('N16 takes a change in a circular model back to the same numbers, digit by digit', () => {
    const made = worked({ A1: 1000, B1: 0.1, C1: '=(A1+D1)/2*B1', D1: '=A1+C1', E1: '=D1/3' }, loops),
      now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const
    const before = made.values('C1', 'D1', 'E1')
    writeCell(made.book, 'S', 'B1', 0.3)
    const settled = settleWorkbook(made.book, now)
    expect(settled?.count).toBe(3)
    writeCell(made.book, 'S', 'B1', 0.1)
    putResults(made.book, Schema.decodeUnknownSync(RecordedResults)(JSON.parse(JSON.stringify(settled?.before))))
    expect(made.values('C1', 'D1', 'E1')).toEqual(before)
    expect(settleWorkbook(made.book, now)).toBeUndefined()
    const sheet = made.book.sheets[0]?.id
    if (sheet !== undefined) made.book.insertRows(sheet, rowKey(1), [{ first: rowKey(2_000_000), count: rowKey(1) }])
    expect(settleWorkbook(made.book, now)).toBeUndefined()
    expect(made.value('C2')).toBe(before[0])
  })
})
