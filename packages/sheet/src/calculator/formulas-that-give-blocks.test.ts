import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, shown } from '../changing/on-the-rich-workbook.ts'
import { doing, made, type Asked } from '../changing/trying-edits.ts'

const type = (at: string, text: string) => ({ edit: 'setCells', at: `S!${at}`, values: [[text]] })
describe('formulas that can give more than one value', () => {
  it('N02 calculates with every cell that two ranges have in common', () => {
    const file = doing(made({ S: { A1: 1, B1: 10, A2: 2, B2: 20 } }), type('D1', '=SUM((A1:B2 B1:B2)*10)'), type('E1', '=SUM(A1:B2 B1:B2)'), type('F1', '=(A1:B2 B2:C2)*10'))
    expect(shown(file, 'S!D1 S!E1 S!F1')).toEqual([300, 30, 200])
  })
  it('N02 gives one answer of AGGREGATE for each rank that is asked', () => {
    const file = doing(made({ S: { A1: 10, A2: 20, A3: 30 } }), type('C1', '=AGGREGATE(15,6,A1:A3,{1;2})'), type('D1', '=SUM(AGGREGATE(15,6,A1:A3,{1;2})*10)'), type('E1', '=AGGREGATE(15,6,A1:A3,2)'), type('F1', '=AGGREGATE(9,6,A1:A3)'))
    expect(shown(file, 'S!C1 S!C2 S!D1 S!E1 S!F1')).toEqual([10, 20, 300, 20, 60])
  })
  it('S12 gives every value of a table that is made after the formula', () => {
    const file = made({ S: { A1: 'Price', B1: 'Qty', C1: 'Value', A2: 10, B2: 3, A3: 20, B3: 4 } }), together = (...edits: readonly Asked[]): unknown => done(file.request(edits, contextOf(), atNine))
    together(type('F1', '=SUM(Deals*2)'), { edit: 'setTable', range: 'S!A1:C3', name: 'Deals' }, type('H1', '=SUM(Deals*2)'))
    expect(shown(file, 'S!F1 S!H1')).toEqual([74, 74])
    together(type('F4', '=SUM(Money*2)'), { edit: 'setTable', table: 'Deals', name: 'Money' })
    expect(shown(file, 'S!F1 S!F4 S!H1')).toEqual([74, 74, 74])
  })
})
