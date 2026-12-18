import { describe, expect, it } from 'vitest'
import { madeFile, opened } from '../file/made-file.ts'
import { atNine, calculated, done, contextOf, openSheet, shown, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { doing, made } from '../changing/trying-edits.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { writtenWorkbook, type WrittenCell } from './written-workbook.ts'

type Cells = { readonly [address: string]: WrittenCell }
const book = (cells: Cells): OpenSheet => made({ S: cells }), type = (at: string, ...values: readonly (string | number)[]) => ({ edit: 'setCells', at: `S!${at}`, values: values.map((v) => [v]) })
const table = (range: string, columnInput: string) => ({ edit: 'setSensitivityTable', range: `S!${range}`, columnInput: `S!${columnInput}` })
const on = (file: OpenSheet, day: string, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): void => { done(file.request([edit], contextOf(), { now: `2026-12-${day}T09:00:00`, fresh: 'no' })) }

describe('everything that a result rests on', () => {
  it('S15 works a saved sensitivity table out again when a row behind it is hidden', () => {
    const rows = '<row r="1"><c r="A1"><v>2</v></c><c r="D1"><f>SUBTOTAL(109,A1:A2)</f><v>12</v></c></row><row r="2"><c r="A2"><v>10</v></c><c r="C2"><v>5</v></c><c r="D2"><f t="dataTable" ref="D2" r1="A1"/><v>15</v></c></row><row r="3"><c r="E3"><f>D2*100</f><v>1500</v></c></row>'
    const file = openSheet(saveSnapshot(opened(madeFile({ sheets: [{ rows }] }))))
    doing(file, { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true })
    expect(shown(file, 'Sheet1!D1 Sheet1!D2 Sheet1!E3')).toEqual([2, 5, 500])
  })
  it('S15 keeps the day of a sensitivity table whose trials alone use it', () => {
    const file = book({ A1: 1, D1: '=IF(A1>1,TODAY(),0)', C2: 1, C3: 2 })
    doing(file, table('C1:D3', 'A1'))
    expect(shown(file, 'S!D3')).toEqual([46_375])
    on(file, '25', { edit: 'recalculate' })
    expect(shown(file, 'S!D3')).toEqual([46_381])
    on(file, '28', type('C3', 3))
    expect(shown(file, 'S!D3')).toEqual([46_381])
  })
  it('S15 works a sensitivity table out again when a merge comes or goes where a trial spills', () => {
    const file = book({ A1: 1, B1: '=SEQUENCE(A1)', D1: '=IFERROR(SUM(B1#),-1)', C2: 1, C3: 3 })
    doing(file, table('C1:D3', 'A1'))
    expect(shown(file, 'S!D3')).toEqual([6])
    doing(file, { edit: 'mergeCells', range: 'S!B3:B4', how: 'merge' })
    expect(shown(file, 'S!D3')).toEqual([-1])
    doing(file, type('C3', 4), { edit: 'mergeCells', range: 'S!B3:B4', how: 'split' })
    expect(shown(file, 'S!D3')).toEqual([10])
  })
  it('N11 follows the format and the width of a cell that a formula asks about', () => {
    const file = book({ A1: 100, B1: '=CELL("format",A1)', C1: '=IF(B1="P0",A1/100,A1)', D1: '=CELL("width",A1)' })
    doing(file, { edit: 'setStyle', range: 'S!A1', numberFormat: '0%' }, { edit: 'setHidden', columns: 'S!A:A', hidden: true })
    expect(shown(file, 'S!B1 S!C1 S!D1')).toEqual(['P0', 1, 0])
  })
  it('N11 follows the format of a whole column, also for a cell that is empty', () => {
    const file = book({ A1: '=CELL("format",F9)', B1: 1 })
    doing(file, { edit: 'setStyle', range: 'S!F:F', numberFormat: '0%' })
    expect(shown(file, 'S!A1')).toEqual(['P0'])
  })
  it('S15 counts what is hidden, how wide and what day it is inside the trials too', () => {
    const file = book({ A1: 1, A5: 10, A6: 20, D1: '=IF(A1>1,SUBTOTAL(109,A5:A6),0)', E1: '=IF(A1>1,CELL("width",H1),0)', F1: '=IF(A1>1,CELL("format",A5),0)', C2: 1, C3: 2 })
    doing(file, table('C1:F3', 'A1'), { edit: 'setHidden', rows: 'S!6:6', hidden: true }, { edit: 'setHidden', columns: 'S!H:H', hidden: true }, { edit: 'setStyle', range: 'S!A5', numberFormat: '0%' })
    expect(shown(file, 'S!D3 S!E3 S!F3')).toEqual([10, 0, 'P0'])
  })
  it('S19 pastes the numbers as they are shown, when the workbook calculates with those', () => {
    const file = openSheet(calculated(writtenWorkbook({ sheets: { S: { A1: 1.234_56 } }, calculation: { precisionAsShown: true } })))
    doing(file, { edit: 'setStyle', range: 'S!A1', numberFormat: '0.00' }, { edit: 'copyCells', from: 'S!A1', to: 'S!B1', what: 'values' }, type('C1', '=A1*1000'), type('D1', '=B1*1000'))
    expect(shown(file, 'S!C1 S!D1')).toEqual([1230, 1230])
  })
  it('N11 draws two numbers for two RAND in one formula, whatever is worked out between them', () => {
    const file = book({ A1: '=RAND()+B1-RAND()', B1: '=0', A2: '=RAND()+B2-RAND()', B2: 0 })
    done(file.request([{ edit: 'recalculate', random: true }], contextOf(), atNine))
    expect(shown(file, 'S!A1')).not.toEqual([0])
  })
})
