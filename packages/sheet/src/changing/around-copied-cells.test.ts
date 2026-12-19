import { describe, expect, it } from 'vitest'
import { writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

const rule = { when: 'value', is: 'lessThan', value: 5, look: { fill: '#FFC7CE' } }, list = { allow: 'list', from: ['Actual', 'Forecast'] }
const cells = { S: { A1: 'Wide', A2: 1, B2: 2, A3: 3, B3: 4, A4: 5, B4: 6, D9: 9 }, Other: { A9: 1 } }
const attached: readonly Asked[] = [{ edit: 'mergeCells', range: 'S!A1:B1', how: 'merge' }, { edit: 'setHyperlink', at: 'S!A2:B2', to: 'https://example.com/' }, { edit: 'setNote', cell: 'S!A3', text: 'Why' }, { edit: 'setConditionalFormats', range: 'S!A3:B4', rules: [rule] }, { edit: 'setInputRule', range: 'S!B2:B4', rule: list }]
const starts: Readonly<Record<string, () => OpenSheet>> = { 'with nothing but values': () => made(cells), 'with links, notes, rules and merged cells': () => doing(made(cells), ...attached) }
const copies: readonly Asked[] = ['S!D1', 'S!D1:G4', 'Other!B2'].flatMap((to) => (['everything', 'formats', 'values', 'formulas'] as const).map((what) => ({ edit: 'copyCells', from: 'S!A1:B4', to, what })))
const around = (at: string, range: string): readonly Asked[] => [
  { edit: 'setHyperlink', at, to: 'https://example.com/new' }, { edit: 'setHyperlink', at: range, to: null }, { edit: 'setNote', cell: at, text: 'New' }, { edit: 'setConditionalFormats', range, rules: [rule] }, { edit: 'setConditionalFormats', range, rules: [] }, { edit: 'setInputRule', range, rule: list }, { edit: 'setInputRule', range, rule: null },
  { edit: 'mergeCells', range, how: 'merge' }, { edit: 'setStyle', range, bold: true }, { edit: 'setCells', at, values: [[7]] }, ...(['content', 'formats', 'notes', 'hyperlinks', 'everything'] as const).map((what) => ({ edit: 'clearCells', range, what })),
]
const lines: readonly Asked[] = ['S', 'Other'].flatMap((sheet) => [2, 3].flatMap((row) => [{ edit: 'insertRows', before: `${sheet}!${row}`, count: 1 }, { edit: 'deleteRows', rows: `${sheet}!${row}:${row}` }, ...['B', 'C', 'E'].flatMap((column) => [{ edit: 'insertColumns', before: `${sheet}!${column}`, count: 1 }, { edit: 'deleteColumns', columns: `${sheet}!${column}:${column}` }])]))

const linked = (file: OpenSheet): string => file.reader.sheets.map((sheet) => sheet.parts.links.map((l) => { const box = boxIn(sheet, l.area); return box === undefined ? 'gone' : writeBox(box) }).join(' ')).join(' | ')
describe('a web link goes with its cells, and with no others', () => {
  for (const [says, edits, where] of [
    ['cells that are moved within the linked ones', [{ edit: 'moveCells', from: 'S!A3:C5', to: 'S!A7' }], 'A1:C2 A7:C7 | '], ['half of the linked cells, moved away', [{ edit: 'moveCells', from: 'S!A1:B3', to: 'S!E5' }], 'C1:C3 E5:F7 | '],
    ['a line put in between', [{ edit: 'insertRows', before: 'S!2', count: 1 }], 'A1:C4 | '], ['a line deleted', [{ edit: 'deleteRows', rows: 'S!2:2' }], 'A1:C2 | '], ['cells pushed in', [{ edit: 'insertCells', range: 'S!A2:C2', shift: 'down' }], 'A1:C4 | '],
  ] as const) it(`S28 ${says}`, () => { expect(linked(doing(made(cells), { edit: 'setHyperlink', at: 'S!A1:C3', to: 'https://example.com/' }, ...edits))).toBe(where) })
})

describe('a source that is cited while somebody puts a line in', () => {
  it('D15 a number typed into the new line is never marked with a source nobody gave it', () => {
    const cite = { edit: 'citeSource', at: 'S!A1:B3', note: 'From the report' }
    for (const other of [{ edit: 'insertRows', before: 'S!2', values: [[7, 8]] }, { edit: 'insertColumns', before: 'S!B', values: [[7], [8]] }]) expect(bothClash(made(cells), cite, other)).toEqual([true, true])
    expect(bothClash(made(cells), cite, { edit: 'insertRows', before: 'S!6', values: [[7, 8]] })).toEqual([false, false])
  })
})

describe('two people around cells that one of them copies', () => {
  for (const [says, start] of Object.entries(starts)) for (const [where, others] of Object.entries({ 'changes what is copied': around('S!A3', 'S!A3:B3'), 'changes where it lands': [...around('S!D3', 'S!D3:E3'), ...around('Other!B4', 'Other!B4:C4')], 'adds or deletes lines': lines })) {
    it(`E03 both notice it, or both orders end in the same cells, when the other ${where}, ${says}`, () => { expect(unlikeOrders(start(), copies, others)).toEqual([]) })
  }
})
