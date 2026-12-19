import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, unlikeOrders, type Asked } from './trying-edits.ts'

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

describe('two people around cells that one of them copies', () => {
  for (const [says, start] of Object.entries(starts)) for (const [where, others] of Object.entries({ 'changes what is copied': around('S!A3', 'S!A3:B3'), 'changes where it lands': [...around('S!D3', 'S!D3:E3'), ...around('Other!B4', 'Other!B4:C4')], 'adds or deletes lines': lines })) {
    it(`E03 both notice it, or both orders end in the same cells, when the other ${where}, ${says}`, () => { expect(unlikeOrders(start(), copies, others)).toEqual([]) })
  }
})
