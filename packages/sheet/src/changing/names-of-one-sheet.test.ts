import { describe, expect, it } from 'vitest'
import { again, formulas, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, type Asked } from './trying-edits.ts'

const type = (at: string, ...values: readonly (string | number)[]): Asked => ({ edit: 'setCells', at, values: values.map((v) => [v]) })
const rates = (): OpenSheet => doing(made({ S: { A1: 1 }, T: { A1: 10, A2: 20, A3: 30 } }, { Rate: '=999' }), { edit: 'setName', name: 'Rate', means: '=T!$A$1', sheet: 'T' }, type('S!C1', '=T!Rate*2'))

describe('a name that belongs to one sheet', () => {
  it('S18 stays the name of that sheet when the sheet is renamed', () => {
    const file = doing(rates(), { edit: 'renameSheet', sheet: 'T', name: 'Other' })
    expect([shown(file, 'S!C1'), formulas(file, 'S!C1')]).toEqual([[20], ['Other!Rate*2']])
    expect([shown(again(file), 'S!C1'), formulas(again(file), 'S!C1')]).toEqual([[20], ['Other!Rate*2']])
  })
  it('S18 gives an error, and never the name of the workbook, once its sheet is deleted', () => {
    const file = doing(rates(), { edit: 'deleteSheet', sheet: 'T' })
    expect([shown(file, 'S!C1'), shown(again(file), 'S!C1')]).toEqual([[{ error: '#REF!' }], [{ error: '#REF!' }]])
  })
  it('S18 gives every value when it grows to several cells', () => {
    const file = doing(rates(), type('S!D1', '=SUM(T!Rate*2)'), { edit: 'setName', name: 'Rate', means: '=T!$A$1:$A$3', sheet: 'T' })
    expect(shown(file, 'S!D1')).toEqual([120])
    doing(file, type('T!A2', 200), type('S!E1', '=SUM(T!Rate*2)'))
    expect(shown(file, 'S!D1 S!E1')).toEqual([480, 480])
  })
})
