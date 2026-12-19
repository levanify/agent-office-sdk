import { atOnce } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { findIn, matchFrom, replaced, replacing, type Wanted } from './finding.ts'

const wanted = (text: string, more: Partial<Wanted> = {}): Wanted => ({ text, inside: 'typed', sameCase: false, wholeCell: false, ...more })
const book = () => writtenWorkbook({ sheets: { One: { B2: 'Net sales', A1: 'sales', C2: 120, D2: { formula: '=SUM(C2)', saved: 120 } }, Two: { A1: 'Sales' } } })
it('S01 finds what was typed or what is shown, row by row and sheet by sheet', () => {
  const file = book(), found = (w: Wanted): readonly string[] => atOnce(findIn(file, file.sheets, w)).list.map(({ sheet, at }) => `${file.sheet(sheet)?.name ?? ''} ${at.row},${at.column}`)
  expect(found(wanted('sales'))).toEqual(['One 1,1', 'One 2,2', 'Two 1,1'])
  expect(found(wanted('Sales', { sameCase: true }))).toEqual(['Two 1,1'])
  expect(found(wanted('sales', { wholeCell: true }))).toEqual(['One 1,1', 'Two 1,1'])
  expect(found(wanted('120'))).toEqual(['One 2,3'])
  expect(found(wanted('120', { inside: 'shown' }))).toEqual(['One 2,3', 'One 2,4'])
  expect(found(wanted('c2'))).toEqual(['One 2,4'])
})
it('S01 goes to the next find after the chosen cell, or the one before it, and around the end', () => {
  const file = book(), { list } = atOnce(findIn(file, file.sheets, wanted('sales'))), order = file.sheets.map((s) => s.id), one = list[0], last = list[2]
  if (one === undefined || last === undefined) throw new Error('Nothing found')
  expect(matchFrom(list, order, one, 1)).toBe(1)
  expect(matchFrom(list, order, { sheet: one.sheet, at: { row: 9, column: 1 } }, 1)).toBe(2)
  expect(matchFrom(list, order, last, 1)).toBe(0)
  expect(matchFrom(list, order, last, -1)).toBe(1)
  expect(matchFrom(list, order, one, -1)).toBe(2)
})
it('S01 replaces every place in a text and types the result as a person would', () => {
  expect(replaced('Sales of sales', wanted('SALES'), 'costs')).toBe('costs of costs')
  expect(replaced('a.b.c', wanted('.'), '$&')).toBe('a$&b$&c')
  expect(replaced('Sales', wanted('sales', { wholeCell: true }), '12')).toBe('12')
  const file = book(), edits = (text: string, by: string): unknown => replacing(file, atOnce(findIn(file, file.sheets, wanted(text))).list, wanted(text), by)
  expect(edits('12', '34')).toEqual([{ edit: 'setCells', at: 'One!C2', values: [[340]] }])
  expect(edits('C2', 'B9')).toEqual([{ edit: 'setCells', at: 'One!D2', values: [['=SUM(B9)']] }])
})
