import { describe, expect, it } from 'vitest'
import { traceOf } from '../read/trace.ts'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, undone, type Asked } from './trying-edits.ts'

const cites: Asked = { edit: 'citeSource', at: 'S!C2:E4', web: 'https://example.com/report' }
const start = (): OpenSheet => doing(made({ S: { C1: 7, C2: 1, D2: 2, E2: 3, C3: 4, D3: 5, E3: 6, C4: 7, D4: 8, E4: 9, G2: 30, G3: 20, G4: 10, H1: '=SUM(C2:E4)' }, T: { A1: 1 } }), cites)
const sourced = (file: OpenSheet, where = 'S!A1:J12'): readonly string[] => { const found = traceOf(file.reader, { place: where, after: undefined, limit: 500 }); return 'refused' in found ? [found.message] : [...new Set(found.sources.filter((s) => s.depth === 0 && s.from.startsWith('A source')).map((s) => s.place.replace(/^.*!/, '')))].sort() }
const nine = ['C2', 'C3', 'C4', 'D2', 'D3', 'D4', 'E2', 'E3', 'E4'], without = (...gone: readonly string[]): readonly string[] => nine.filter((a) => !gone.includes(a))

describe('a source of several cells', () => {
  it('L05 belongs to each of them, asked one by one or together', () => {
    const file = start()
    expect([sourced(file, 'S!C2'), sourced(file, 'S!E4'), sourced(file, 'S!C1'), sourced(file, 'S!C2:E4')]).toEqual([['C2'], ['E4'], [], nine])
    const missing = traceOf(file.reader, { place: undefined, after: undefined, limit: 100, only: 'no_source' })
    expect('refused' in missing ? [] : missing.sources.map((s) => s.place)).toEqual(['S!C1', 'S!G2', 'S!G3', 'S!G4', 'T!A1'])
    const total = traceOf(file.reader, { place: 'S!H1', after: undefined, limit: 100 })
    expect('refused' in total ? '' : total.sources.find((s) => s.place === 'S!C2:E4')?.from).toBe('A range with 0 formulas and 9 typed numbers')
  })
  for (const [says, edits, after] of [
    ['a new row inside them is empty', [{ edit: 'insertRows', before: 'S!3', count: 1 }], [...nine, 'C5', 'D5', 'E5']],
    ['a new row inside them brings a number without a source', [{ edit: 'insertRows', before: 'S!3', values: [[null, null, 50, 51, 52]] }], ['C2', 'C4', 'C5', 'D2', 'D4', 'D5', 'E2', 'E4', 'E5']],
    ['a row of them is deleted', [{ edit: 'deleteRows', rows: 'S!2:2' }], ['C2', 'C3', 'D2', 'D3', 'E2', 'E3']],
    ['one of them is typed over', [{ edit: 'setCells', at: 'S!D3', values: [[55]], linksMayGo: true }], without('D3')],
    ['one of them has a source of its own as well', [{ edit: 'citeSource', at: 'S!D3', note: 'Our estimate' }], nine],
    ['one of them is typed over and cited again', [{ edit: 'setCells', at: 'S!D3', values: [[55]], linksMayGo: true }, { edit: 'citeSource', at: 'S!D3', note: 'Our estimate' }], nine],
    ['one of them is cleared', [{ edit: 'clearCells', range: 'S!C2', what: 'content', linksMayGo: true }], without('C2')],
    ['one of them is moved away', [{ edit: 'moveCells', from: 'S!D3', to: 'S!J9' }], [...without('D3'), 'J9']],
    ['a column of them is moved away', [{ edit: 'moveCells', from: 'S!E1:E5', to: 'S!I1' }], ['C2', 'C3', 'C4', 'D2', 'D3', 'D4', 'I2', 'I3', 'I4']],
    ['some are pushed down', [{ edit: 'insertCells', range: 'S!D3:D3', shift: 'down' }], ['C2', 'C3', 'C4', 'D2', 'D4', 'D5', 'E2', 'E3', 'E4']],
    ['some are pulled up', [{ edit: 'deleteCells', range: 'S!D2:D2', shift: 'up' }], without('D4')],
    ['two of their rows are sorted with others', [{ edit: 'setCells', at: 'S!C5', values: [[10, 11, 12, null, 1]] }, { edit: 'sort', range: 'S!C4:G5', headings: false, by: [{ column: 'G' }] }], ['C2', 'C3', 'C5', 'D2', 'D3', 'D5', 'E2', 'E3', 'E5']],
    ['all of them are sorted', [{ edit: 'sort', range: 'S!C2:G4', headings: false, by: [{ column: 'G' }] }], nine],
  ] as const) it(`L05 stays right when ${says}`, () => {
    const file = start()
    for (const edit of edits) { expect(undone(file, edit)).toBe(true); doing(file, edit) }
    expect(sourced(file)).toEqual([...after].sort())
  })
  it('L05 goes with cells to another sheet', () => {
    const file = doing(start(), { edit: 'moveCells', from: 'S!C3:E3', to: 'T!A5' })
    expect([sourced(file), sourced(file, 'T!A1:J12')]).toEqual([without('C3', 'D3', 'E3'), ['A5', 'B5', 'C5']])
  })
})
