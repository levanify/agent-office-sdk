import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { UserText } from '@office/core'
import { saveSnapshot, sheet } from '../public.ts'
import { settleWorkbook } from './settle.ts'
import { worked, WorkedWorkbook } from './worked-workbook.ts'
import { writeCell, type WrittenCell } from './written-workbook.ts'

const price = (formula: string, saved: number | string): WrittenCell => ({ formula, saved })
const never = (formula: string): WrittenCell => ({ formula })
describe('results that only Excel can work out', () => {
  it('N13 keeps the saved result of the whole cell', () => {
    const made = worked({
      A1: 1,
      B1: price('=2*_xll.PRICE(A1)', 100),
      C1: price('=IF(A1=1,7,_xll.PRICE(A1))', 7),
      D1: price('=IFERROR(_xll.PRICE(A1),0)', 100),
    })
    expect(made.values('B1', 'C1', 'D1')).toEqual([100, 7, 100])
    expect(made.states('B1', 'C1', 'D1')).toEqual(['saved', 'calculated', 'saved'])
  })
  it('N13 never takes an old result for the branch that nobody worked out', () => {
    const made = worked({ A1: 2, B1: 5, C1: price('=IF(A1,7,_xll.PRICE(B1))', 7) })
    made.type({ A1: 0 })
    expect([made.state('C1'), made.value('C1')]).toEqual(['missing', null])
    made.type({ A1: 2 })
    expect([made.state('C1'), made.value('C1')]).toEqual(['calculated', 7])
  })
  it('N13 marks a result out of date when what it reads has changed, and only then', () => {
    const made = worked({
      A1: 1,
      B1: 5,
      C1: 3,
      D1: price('=_xll.PRICE(A1)+B1', 105),
      E1: price('=D1*2', 210),
      F1: price('=C1*2', 6),
    })
    made.type({ C1: 4 })
    expect(made.states('D1', 'E1', 'F1')).toEqual(['saved', 'calculated', 'calculated'])
    made.type({ B1: 6 })
    expect(made.states('D1', 'E1')).toEqual(['out_of_date', 'out_of_date'])
    expect(made.values('D1', 'E1')).toEqual([105, 210])
    made.type({ B1: 5 })
    expect(made.states('D1', 'E1')).toEqual(['saved', 'calculated'])
    expect(made.values('D1', 'E1')).toEqual([105, 210])
  })
  it('N13 sees a change where OFFSET or a name points', () => {
    const made = worked(
      { A1: 1, A2: 2, A5: 3, B1: price('=_xll.PRICE(OFFSET(A1,1,0))', 100), B2: price('=_xll.PRICE(Rate)', 50) },
      { names: { Rate: '=S!$A$5' } },
    )
    made.type({ A2: 3 })
    expect(made.states('B1', 'B2')).toEqual(['out_of_date', 'saved'])
    made.type({ A5: 4 })
    expect(made.state('B2')).toBe('out_of_date')
  })
  it('N13 lets nothing swallow a number that is not known', () => {
    const uses = [
      '=A2',
      '=SUM(A2)',
      '=COUNT(A2)',
      '=IFERROR(A2,0)',
      '=A2&""',
      '=SUMPRODUCT(A2:A2,A2:A2)',
      '=IF(A2>0,1,2)',
      '=ISERROR(A2)',
      '=COUNTA(A:A)',
    ]
    const made = worked({
      A1: 1,
      A2: never('=_xll.PRICE(A1)'),
      ...Object.fromEntries(uses.map((f, i) => [`B${i + 1}`, f])),
    })
    expect(uses.map((_, i) => made.state(`B${i + 1}`))).toEqual(uses.map(() => 'missing'))
  })
  it('N13 answers a lookup only when no unknown number could change it, in short and long tables [cap:SH-30]', () => {
    const askedOf = (rows: number) => {
      const last = rows + 10,
        keys = `A1:A${rows}`,
        table = `A1:B${rows}`
      const past = [
        `=MATCH(${last},${keys},0)`,
        `=VLOOKUP(${last},${table},2,FALSE)`,
        `=XLOOKUP(${last},${keys},B1:B${rows})`,
        `=INDEX(B1:B${rows},MATCH(${last},${keys},0))`,
        `=MATCH(-5,${keys},0)`,
        `=IFERROR(VLOOKUP(-5,${table},2,FALSE),0)`,
        `=COUNTIF(${keys},${last})`,
        `=SUMIF(${keys},${last},B1:B${rows})`,
      ]
      const onIt = [`=VLOOKUP(14,${table},2,FALSE)`, `=XLOOKUP(14,${keys},B1:B${rows})`, `=INDEX(B1:B${rows},4)`]
      const beside = [
        `=VLOOKUP(${last},${table},2,FALSE)`,
        `=XLOOKUP(${last},${keys},B1:B${rows})`,
        `=INDEX(B1:B${rows},MATCH(${last},${keys},0))`,
      ]
      return { past, onIt, beside, last }
    }
    for (const rows of [6, 3000]) {
      const { past, onIt, beside, last } = askedOf(rows)
      const cells = (unknown: string): Record<string, WrittenCell | number> => ({
        ...Object.fromEntries(
          Array.from({ length: rows }, (_, i): readonly (readonly [string, number])[] => [
            [`A${i + 1}`, i + 11],
            [`B${i + 1}`, (i + 11) * 10],
          ]).flat(),
        ),
        [unknown]: never('=_xll.PRICE(1)'),
      })
      const placed = (formulas: readonly string[]) => Object.fromEntries(formulas.map((f, i) => [`D${i + 1}`, f])),
        names = (formulas: readonly string[]) => formulas.map((_, i) => `D${i + 1}`)
      const key = worked({ ...cells('A4'), ...placed(past) })
      expect(names(past).map((n) => key.state(n))).toEqual(past.map(() => 'missing'))
      const value = worked({ ...cells('B4'), ...placed([...onIt, ...beside]) }),
        all = names([...onIt, ...beside])
      expect(all.map((n) => value.state(n))).toEqual([...onIt.map(() => 'missing'), ...beside.map(() => 'calculated')])
      expect(all.slice(onIt.length).map((n) => value.value(n))).toEqual(beside.map(() => last * 10))
    }
  })
  it('N13 goes on calculating what does not use it', () => {
    const made = worked({
      A1: 1,
      B1: price('=_xll.PRICE(A1)', 100),
      B2: price('=B1', 100),
      B3: price('=SUM(B1)', 100),
      B4: price('=A1+1', 2),
    })
    made.type({ A1: 2 })
    expect(made.states('B1', 'B2', 'B3', 'B4')).toEqual(['out_of_date', 'out_of_date', 'out_of_date', 'calculated'])
    expect(made.value('B4')).toBe(3)
  })
  it('N13 tells the error #N/A from a text that looks like it', () => {
    const made = worked({ A1: { error: '#N/A' }, B1: price('=_xll.PRICE(A1)', 100) })
    made.type({ A1: '#N/A' })
    expect(made.state('B1')).toBe('out_of_date')
  })
  it('N26 takes an empty text that Excel saved as an answer', () => {
    const made = worked({ A1: 1, B1: price('=_xll.PRICE(A1)', ''), C1: price('=B1&"x"', 'x') })
    expect([made.state('B1'), made.value('C1'), made.state('C1')]).toEqual(['saved', 'x', 'calculated'])
  })
  it('N13 keeps what Excel made of another workbook, and of a data table whose headings move with its input', () => {
    const made = worked({
      A1: 1,
      B1: price('=[1]Other!A1+A1', 11),
      C2: '=A1',
      D1: price('=A1*2', 2),
      D2: { formula: '=TABLE(,A1)', saved: 2, kind: 'data_table', area: 'D2:D3' },
    })
    expect(made.states('B1', 'D2')).toEqual(['saved', 'saved'])
    made.type({ A1: 2 })
    expect(made.states('B1', 'D2')).toEqual(['out_of_date', 'out_of_date'])
  })
})
describe('a spreadsheet that is opened and then changed', () => {
  it('N13 marks only what reads the changed cell, from the first edit on', () => {
    const { book: stored } = new WorkedWorkbook({
      sheets: {
        S: { A1: 1, A2: 5, B1: price('=A1*2', 2), C1: price('=_xll.PRICE(A1)', 100), C2: price('=_xll.PRICE(A2)', 50) },
      },
    })
    const book = sheet.open(saveSnapshot(stored)),
      result = (address: string): unknown => {
        const found = book.find(address)
        return found?.sheet.cell(found.area.fromRow, found.area.fromColumn)?.result
      }
    writeCell(book, 'S', 'A1', 3)
    settleWorkbook(book, { now: '2026-12-19T10:00:00', fresh: 'no' })
    expect(['B1', 'C1', 'C2'].map(result)).toEqual([
      { state: 'calculated', value: 6 },
      { state: 'out_of_date', lastKnown: 100 },
      { state: 'saved', value: 50 },
    ])
  })
})
describe('a file that may have been saved without calculating', () => {
  const cells = { A1: 2, B1: price('=A1*2', 4), C1: price('=_xll.PRICE(A1)', 9), D1: price('=C1+1', 10) }
  it('N26 doubts what only Excel knows when the file calculates by hand', () => {
    const made = worked(cells, { calculation: { mode: 'manual' } })
    expect(made.states('B1', 'C1', 'D1')).toEqual(['calculated', 'may_be_old', 'may_be_old'])
    expect(made.values('B1', 'C1', 'D1')).toEqual([4, 9, 10])
    made.type({ A1: 3 })
    expect(made.states('B1', 'C1', 'D1')).toEqual(['calculated', 'out_of_date', 'out_of_date'])
  })
  it('N26 doubts it when a result we can work out differs, and lists the difference', () => {
    const made = new WorkedWorkbook({ sheets: { S: { ...cells, B1: price('=A1*2', 5) } } })
    expect(made.value('B1')).toBe(5)
    expect(made.calculator.differences()).toMatchObject([{ saved: 5, calculated: 4 }])
    expect(made.states('C1', 'D1')).toEqual(['may_be_old', 'may_be_old'])
    expect(made.settle()).toMatchObject([
      { before: { state: 'saved', value: 5 }, after: { state: 'calculated', value: 4 } },
    ])
    expect(made.settle()).toEqual([])
  })
  it('N26 does not doubt it for rounding in the last digits or another way to group thousands', () => {
    const made = new WorkedWorkbook({
      sheets: {
        S: {
          ...cells,
          A2: 672750,
          B1: price('=A1*2', 4.000000000004),
          B2: price('=TEXT(A2,"#,##0")&" INR"', '6,72,750 INR'),
        },
      },
    })
    expect(made.calculator.differences()).toHaveLength(2)
    expect(made.states('C1', 'D1')).toEqual(['saved', 'calculated'])
    expect(made.value('B2')).toBe('6,72,750 INR')
  })
  it('N26 moves nothing in a file that agrees, and keeps the digits Excel saved', () => {
    const made = new WorkedWorkbook({
      sheets: { S: { A1: 0.1, A2: 0.2, B1: price('=A1+A2', 0.3), C1: price('=B1*3', 0.9) } },
    })
    expect(made.settle()).toEqual([])
    expect(made.values('B1', 'C1')).toEqual([0.3, 0.9])
    expect(made.calculator.differences()).toEqual([])
  })
})
describe('the day and random numbers', () => {
  it('N25 moves TODAY in a step of its own', () => {
    const made = new WorkedWorkbook({
      sheets: { S: { A1: price('=TODAY()', 46_374), B1: price('=A1+1', 46_375), C1: 1 } },
    })
    expect(made.values('A1', 'B1')).toEqual([46_374, 46_375])
    expect(made.settle('day')).toHaveLength(2)
    expect(made.values('A1', 'B1')).toEqual([46_375, 46_376])
    made.goTo('2026-12-20T00:10:00')
    expect(made.type({ C1: 2 })).toEqual([])
    expect(made.settle('day')).toHaveLength(2)
    expect(made.value('A1')).toBe(46_376)
  })
  it('N25 takes the day that the file names before the day it is', () => {
    const made = worked(
      { A1: '=TODAY()', B1: '=YEAR(A1)*100+MONTH(A1)' },
      { calculation: { day: Schema.decodeUnknownSync(UserText)('2020-02-29T23:59:00') } },
    )
    expect(made.values('A1', 'B1')).toEqual([43_890, 202_002])
  })
})
