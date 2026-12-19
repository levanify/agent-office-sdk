import { describe, expect, it } from 'vitest'
import { traceOf } from '../read/trace.ts'
import { atNine, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { shownAt } from '../read/places.ts'
import { placeFrom } from '@office/core'
import { bothClash, doing, made, refusedFor, undone, type Asked } from './trying-edits.ts'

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
    ['the source of one is taken away', [{ edit: 'removeSource', at: 'S!D3' }], without('D3')],
    ['the source of some is taken away, named with cells around them', [{ edit: 'removeSource', at: 'S!D3:J9' }], without('D3', 'D4', 'E3', 'E4')],
    ['the source of a column is taken away', [{ edit: 'removeSource', at: 'S!D:D' }], without('D2', 'D3', 'D4')],
    ['the source of one is taken away twice over', [{ edit: 'removeSource', at: 'S!D3' }, { edit: 'removeSource', at: 'S!E4' }], without('D3', 'E4')],
    ['all of it is taken away', [{ edit: 'removeSource', at: 'S!C2:E4' }], []],
    ['all of them are sorted', [{ edit: 'sort', range: 'S!C2:G4', headings: false, by: [{ column: 'G' }] }], nine],
  ] as const) it(`L05 stays right when ${says}`, () => {
    const file = start()
    for (const edit of edits) { expect(undone(file, edit)).toBe(true); doing(file, edit) }
    expect(sourced(file)).toEqual([...after].sort())
  })
  it('L05 is taken away whole by its ID, and cannot be taken from a cell without one', () => {
    const file = start(), [source] = file.reader.margin.sources
    expect([refusedFor(file, { edit: 'removeSource', at: 'S!C1' }), refusedFor(file, { edit: 'removeSource', at: 'S!G2:J9' })]).toEqual(['deleted', 'deleted'])
    expect(sourced(doing(file, { edit: 'removeSource', at: source?.id ?? '' }))).toEqual([])
  })
  it('L05 is taken from the same cell when somebody typed over another one first', () => {
    const file = start(), other = openSheet(file.save()), gone = done(other.request([{ edit: 'removeSource', at: 'S!E4' }], contextOf('u_2', 'z'), atNine))
    doing(file, { edit: 'setCells', at: 'S!D3', values: [[55]], linksMayGo: true })
    done(file.accept(gone.edits, atNine))
    expect(sourced(file)).toEqual(without('D3', 'E4'))
  })
  for (const at of ['S!C:C', 'S!3:3']) it(`L05 cited for ${at}, covers new cells there too, until somebody types another number in one`, () => {
    const file = doing(made({ S: { C1: 7, C2: 1, C3: 2, D3: 5, E1: 1 } }), { edit: 'citeSource', at, web: 'https://example.com/report' }), where = (): unknown => file.reader.margin.sources.map((s) => file.reader.addressOf(s.at))
    doing(file, { edit: 'insertRows', before: 'S!2', count: 2 })
    expect(where()).toEqual([at === 'S!C:C' ? 'S!C:C' : 'S!5:5'])
    expect(refusedFor(file, { edit: 'setCells', at: at === 'S!C:C' ? 'S!C3' : 'S!J5', values: [[55]] })).toBe('linked')
    doing(file, { edit: 'setCells', at: at === 'S!C:C' ? 'S!C3' : 'S!J5', values: [[55]], linksMayGo: true })
    expect(where()).toEqual(at === 'S!C:C' ? ['S!C1:C2', 'S!C4:C1048576'] : ['S!A5:I5', 'S!K5:XFD5'])
  })
  it('L05 goes with cells to another sheet', () => {
    const file = doing(start(), { edit: 'moveCells', from: 'S!C3:E3', to: 'T!A5' })
    expect([sourced(file), sourced(file, 'T!A1:J12')]).toEqual([without('C3', 'D3', 'E3'), ['A5', 'B5', 'C5']])
  })
})

describe('sources and links under a merged cell', () => {
  const cite = (at: string): Asked => ({ edit: 'citeSource', at: `S!${at}`, note: 'Reviewed' }), merge = (range: string, more: object = {}): Asked => ({ edit: 'mergeCells', range: `S!${range}`, how: 'merge', contentMayGo: true, ...more })
  const cited = (file: OpenSheet): readonly string[] => file.reader.margin.sources.flatMap((s) => shownAt(file.reader, placeFrom(s.at)) ?? [])
  for (const [says, at, range] of [['the first cell, which is blank', 'A1', 'A1:B1'], ['a covered blank cell', 'A2', 'A1:B2'], ['a covered cell with a number', 'B1', 'A1:B2'], ['a range that the block cuts', 'A2:A9', 'A1:B3']] as const) it(`S29 L05 a merge asks before the source of ${says} goes`, () => {
    const start = (): OpenSheet => made({ S: { B1: 123, D1: 1 } }), file = doing(start(), cite(at))
    expect(refusedFor(file, merge(range))).toBe('linked')
    expect(bothClash(start(), cite(at), merge(range))).toEqual([true, true])
    expect(undone(file, merge(range, { linksMayGo: true }))).toBe(true)
    expect(cited(doing(file, merge(range, { linksMayGo: true })))).toEqual(at === 'A2:A9' ? ['S!A4:A9'] : [])
  })
  it('S29 L05 a merge leaves the source of the cell that stays, and those beside it', () => {
    const file = doing(made({ S: { A1: 5, D1: 1 } }), cite('A1'), cite('D1'), merge('A1:B2'))
    expect([...cited(file)].sort()).toEqual(['S!A1', 'S!D1'])
    expect(bothClash(made({ S: { A1: 5, D1: 1 } }), cite('D1'), merge('A1:B2'))).toEqual([false, false])
  })
})
